"""Reconciliation logic: reads the monthly workbook and matches orders to payments.

Kept separate from the Streamlit page so the money calculations can be tested.
"""
import io
from dataclasses import dataclass, field

import pandas as pd

# A sheet matches if its name contains every keyword, so "CashFree Recon July" works too.
SHEETS = {
    "orders": ("order", "level"),
    "cashfree": ("cashfree",),
    "easebuzz": ("easebuzz",),
    "shipdelight": ("shipdelight",),
    "wiq": ("wiq",),
}
BLANK_KEYS = {"", "nan", "none", "nat", "<na>"}


# ---------- cleaning ----------

def to_money(s: pd.Series) -> pd.Series:
    txt = (
        s.astype("string")
        .str.replace("\u00a0", " ", regex=False)
        .str.replace(r"₹|,|\bINR\b|\bRs\b\.?", "", regex=True)
        .str.strip()
        .str.replace(r"^\((.*)\)$", r"-\1", regex=True)
    )
    return pd.to_numeric(txt, errors="coerce").astype("float64")


def parse_dt(s: pd.Series) -> pd.Series:
    """Parse dates, reading 05/06/2025 as 5 June (the Indian order)."""
    txt = s.astype("string").str.strip()
    # Drop a time zone offset and keep the local time, so late-night payments keep their day.
    txt = txt.str.replace(
        r"(\d{2}:\d{2}(?::\d{2}(?:\.\d+)?)?)\s*(?:Z|[+-]\d{2}:?\d{2})$", r"\1", regex=True)
    # ISO dates are handled separately: with dayfirst=True pandas would swap their
    # month and day as well, turning 2025-06-05 into 6 May.
    iso = txt.str.match(r"^\d{4}-\d{2}-\d{2}").fillna(False).astype(bool)
    out = pd.Series(pd.NaT, index=s.index, dtype="datetime64[ns]")
    for mask, dayfirst in ((iso, False), (~iso, True)):
        if mask.any():
            parsed = pd.to_datetime(
                txt[mask].astype(object), errors="coerce", format="mixed", dayfirst=dayfirst
            )
            out.loc[mask] = parsed.astype("datetime64[ns]")
    return out


def clean_key(s: pd.Series) -> pd.Series:
    """Normalise an ID so both sides of a match look the same. Blank becomes missing."""
    txt = (
        s.astype("string")
        .str.replace("#", "", regex=False)
        .str.replace(r"^\s*pg:", "", regex=True)
        .str.strip()
        .str.replace(r"^(\d+)\.0$", r"\1", regex=True)  # Excel numbers read as 1001.0
    )
    return txt.mask(txt.str.lower().isin(BLANK_KEYS))


def pick_col(df: pd.DataFrame, candidates: list[str]) -> str | None:
    lookup = {str(c).lower().strip(): c for c in df.columns}
    for cand in candidates:
        if cand.lower().strip() in lookup:
            return lookup[cand.lower().strip()]
    return None


def money_col(df, col):
    return to_money(df[col]) if col else pd.Series(0.0, index=df.index, dtype="float64")


def date_col(df, col):
    return parse_dt(df[col]) if col else pd.Series(pd.NaT, index=df.index, dtype="datetime64[ns]")


def key_col(df, col):
    return clean_key(df[col]) if col else pd.Series(pd.NA, index=df.index, dtype="string")


def drop_duplicate_keys(df: pd.DataFrame) -> pd.DataFrame:
    """Keep the latest row per ID. Rows without an ID are separate payments: keep them all."""
    df = df.sort_values("_time", kind="stable", na_position="first")
    return df[df["_key"].isna() | ~df.duplicated("_key", keep="last")]


# ---------- reading ----------

def find_sheet(names: list[str], keywords: tuple[str, ...]) -> str | None:
    for name in names:
        if all(k in name.lower() for k in keywords):
            return name
    return None


def read_sheet(xls: pd.ExcelFile, sheet: str, markers: list[list[str]]) -> pd.DataFrame:
    """Read a sheet whose header row may sit below a title, as text so IDs stay exact."""
    raw = pd.read_excel(xls, sheet_name=sheet, header=None, dtype=str)
    if raw.empty:
        return pd.DataFrame()
    header_row = 0
    for i in range(len(raw)):
        cells = {str(x).lower().strip() for x in raw.iloc[i]}
        if any(all(m.lower() in cells for m in group) for group in markers):
            header_row = i
            break

    df = raw.iloc[header_row + 1:].copy()
    names, seen = [], {}
    for pos, value in enumerate(raw.iloc[header_row]):
        name = str(value).strip() if pd.notna(value) else f"Unnamed {pos + 1}"
        seen[name] = seen.get(name, 0) + 1
        names.append(name if seen[name] == 1 else f"{name} ({seen[name]})")
    df.columns = names
    df = df.dropna(axis=0, how="all")
    # A "Total" line at the bottom would otherwise be counted as one more payment.
    first_cell = df.bfill(axis=1).iloc[:, 0].astype("string").str.strip()
    is_total = first_cell.str.match(r"(?i)^(grand|sub)?[\s-]*total\b").fillna(False).astype(bool)
    return df[~is_total].reset_index(drop=True)


def load_workbook(file) -> tuple[dict[str, pd.DataFrame], dict[str, str | None]]:
    xls = pd.ExcelFile(file)
    markers = {
        "orders": [["Payment ID"], ["Platform Order ID"]],
        "cashfree": [["CashFree Reference Id"], ["Transaction Amount", "Settlement Date"]],
        "easebuzz": [["Easebuzz ID"]],
        "shipdelight": [["Orderno"], ["Order ID"], ["Platform Order ID"]],
        "wiq": [["Net Settlement Amount"], ["Order ID", "Amount"]],
    }
    found = {key: find_sheet(xls.sheet_names, words) for key, words in SHEETS.items()}
    frames = {
        key: read_sheet(xls, sheet, markers[key]) if sheet else pd.DataFrame()
        for key, sheet in found.items()
    }
    return frames, found


# ---------- reconciliation ----------

@dataclass
class Result:
    totals: dict = field(default_factory=dict)
    daily: dict = field(default_factory=dict)
    exceptions: dict = field(default_factory=dict)
    columns: dict = field(default_factory=dict)
    warnings: list = field(default_factory=list)
    wiq_kind: str = "unknown"


def _daily(df: pd.DataFrame, date: str, cols: dict[str, str]) -> pd.DataFrame:
    df = df[df[date].notna()]
    return df.groupby(df[date].dt.date)[list(cols)].sum().rename(columns=cols).rename_axis("day")


def _merge(orders, other, order_key, suffix):
    """Attach payment rows to orders. Blank IDs never match each other."""
    right = other[other["_key"].notna()]
    return orders.merge(
        right, left_on=order_key, right_on="_key", how="left", suffixes=("", suffix), indicator="_match"
    ).assign(_match=lambda d: d["_match"] == "both")


def reconcile(frames: dict[str, pd.DataFrame], tolerance: float = 1.0) -> Result:
    """Match orders against every payment source. Raises ValueError if orders are unusable."""
    r = Result()
    o = frames["orders"].copy()

    # ----- orders -----
    c = {
        "Payment ID": pick_col(o, ["Payment ID", "payment_id"]),
        "Order ID": pick_col(o, ["Platform Order ID", "Order ID", "Platform ID"]),
        "Payment Mode": pick_col(o, ["Payment Mode", "Mode"]),
        "Paid by Customer": pick_col(o, ["Paid by Customer", "Paid Amount", "Grand Total"]),
        "Created": pick_col(o, ["Created Date & Time (IST)", "Created Date", "Created At", "Created"]),
        "Order Tags": pick_col(o, ["Order Tags", "Tags"]),
    }
    missing = [n for n in ("Payment ID", "Order ID", "Paid by Customer") if not c[n]]
    if missing:
        raise ValueError(f"The orders sheet has no column for: {', '.join(missing)}.")

    o["_payment"] = clean_key(o[c["Payment ID"]])
    if c["Order Tags"]:
        from_tags = o[c["Order Tags"]].astype("string").str.extract(r"pg:\s*([\w-]+)", expand=False)
        o["_payment"] = o["_payment"].fillna(clean_key(from_tags))
    o["_order"] = clean_key(o[c["Order ID"]])
    o["_paid"] = money_col(o, c["Paid by Customer"])
    o["_created"] = date_col(o, c["Created"])

    # The export has an unnamed-purpose amount column right after "UTM Content" that
    # Cashfree amounts are compared with. Use it only if it really holds amounts.
    o["_paid_cf"] = o["_paid"]
    utm = pick_col(o, ["UTM Content"])
    originals = list(frames["orders"].columns)
    c["Cashfree comparison"] = c["Paid by Customer"]
    if utm and originals.index(utm) + 1 < len(originals):
        candidate = originals[originals.index(utm) + 1]
        amounts = to_money(o[candidate])
        if amounts.notna().mean() > 0.5:
            o["_paid_cf"] = amounts.fillna(o["_paid"])
            c["Cashfree comparison"] = candidate
    r.columns["Orders"] = c

    if c["Payment Mode"]:
        is_cod = o[c["Payment Mode"]].astype("string").str.contains(
            r"\bCOD\b|CASH\s*ON\s*DELIVERY", case=False, regex=True
        ).fillna(False).astype(bool)
    else:
        is_cod = pd.Series(False, index=o.index)
        r.warnings.append("No Payment Mode column, so every order is treated as prepaid.")
    prepaid, cod = o[~is_cod], o[is_cod]
    repeats = int(o["_order"].dropna().duplicated().sum())
    if repeats:
        r.warnings.append(
            f"{repeats} order rows repeat an order ID. If these are line items of the same "
            "order, 'Paid by Customers' counts them more than once."
        )

    # ----- Cashfree -----
    cf = frames["cashfree"].copy()
    c = {
        "Reference ID": pick_col(cf, [
            "CashFree Reference Id", "CashFree Reference", "Payment ID", "payment_id", "Reference ID"]),
        "Collected": pick_col(cf, ["Transaction Amount", "Event Amount", "Amount", "Total Amount"]),
        "Settled": pick_col(cf, [
            "Net Settlement Amount", "Event Settlement Amount", "Net Settlement", "Settled Amount"]),
        "Time": pick_col(cf, ["Transaction Time", "Event Time", "Processed On", "Settlement Date"]),
        "Service fee": pick_col(cf, ["Transaction Service Charge", "Service Charge", "Service Fee"]),
        "GST": pick_col(cf, ["Txn ST/GST", "GST", "Tax"]),
    }
    r.columns["Cashfree"] = c
    cf["_key"], cf["_time"] = key_col(cf, c["Reference ID"]), date_col(cf, c["Time"])
    for col, name in (("_cf_amount", "Collected"), ("_cf_net", "Settled"),
                      ("_cf_fee", "Service fee"), ("_cf_gst", "GST")):
        cf[col] = money_col(cf, c[name])
    cf = drop_duplicate_keys(cf)

    # ----- Easebuzz -----
    eb = frames["easebuzz"].copy()
    c = {
        "Easebuzz ID": pick_col(eb, ["Easebuzz ID", "Payment ID", "payment_id", "Reference ID"]),
        "Amount": pick_col(eb, ["Amount", "Total Amount"]),
        "Time": pick_col(eb, ["Date of Transaction", "Date", "Txn Date"]),
        "Status": pick_col(eb, ["Status", "Payment Status", "Txn Status", "Transaction Status"]),
    }
    r.columns["Easebuzz"] = c
    eb["_key"], eb["_time"] = key_col(eb, c["Easebuzz ID"]), date_col(eb, c["Time"])
    eb["_eb_amount"] = money_col(eb, c["Amount"])
    if c["Status"]:
        status = eb[c["Status"]].astype("string").str.lower()
        # Whole words: "unsuccessful" contains "success" and "unsettled" contains "settled".
        good = status.str.contains(r"\b(?:success|successful|captured|settled)\b", regex=True)
        bad = status.str.contains(
            r"unsuccess|fail|bounce|cancel|void|chargeback|refund|declin|dropped", regex=True)
        eb["_bad"] = bad.fillna(False).astype(bool)
        eb["_success"] = good.fillna(False).astype(bool) & ~eb["_bad"]
    else:
        eb["_success"], eb["_bad"] = True, False
    eb = drop_duplicate_keys(eb)
    for name, df in (("Cashfree", cf), ("Easebuzz", eb)):
        no_id = int((df["_key"].isna()).sum())
        if no_id:
            r.warnings.append(f"{no_id} {name} rows have no ID. They count in the totals but cannot be matched.")
    eb_ok = eb[eb["_success"].astype(bool)]

    # ----- Shipdelight -----
    sh = frames["shipdelight"].copy()
    c = {
        "Order ID": pick_col(sh, ["Orderno", "Platform Order ID", "Order ID"]),
        "Collected": pick_col(sh, ["Collected Amount", "Collected", "Amount"]),
        "Remitted": pick_col(sh, [
            "Remitted Amount", "Remitted", "Net Remittance", "Settlement Amount", "Paid Amount"]),
        "Delivered": pick_col(sh, ["Delivered Date", "Delivery Date", "Delivered"]),
    }
    r.columns["Shipdelight"] = c
    sh["_key"], sh["_time"] = key_col(sh, c["Order ID"]), date_col(sh, c["Delivered"])
    sh["_collected"], sh["_remitted"] = money_col(sh, c["Collected"]), money_col(sh, c["Remitted"])

    # ----- WIQ: either settlement batches or one row per order -----
    wiq = frames["wiq"].copy()
    net = pick_col(wiq, ["Net Settlement Amount", "Net Settlement", "Settlement Amount"]) or next(
        (x for x in wiq.columns if all(w in str(x).lower() for w in ("net", "settlement", "amount"))), None)
    c = {
        "Net settlement": net,
        "Order ID": pick_col(wiq, ["Order ID", "Platform Order ID", "Orderno"]),
        "Amount": pick_col(wiq, ["Amount", "Collected Amount"]),
        "Delivered": pick_col(wiq, ["Delivered Date", "Delivery Date"]),
    }
    r.columns["WIQ"] = c
    if net:
        r.wiq_kind = "batch"
        r.totals["wiq_net"] = float(to_money(wiq[net]).sum())
    elif c["Order ID"] and c["Amount"]:
        r.wiq_kind = "per-order"
        wiq["_key"], wiq["_time"] = clean_key(wiq[c["Order ID"]]), date_col(wiq, c["Delivered"])
        wiq["_wiq_amount"] = to_money(wiq[c["Amount"]])
        r.totals["wiq_expected"] = float(wiq["_wiq_amount"].sum())
        r.totals["wiq_delivered"] = float(wiq.loc[wiq["_time"].notna(), "_wiq_amount"].sum())

    # ----- totals and trends -----
    r.totals.update(
        orders=len(o), paid=float(o["_paid"].sum()),
        cf_collected=float(cf["_cf_amount"].sum()), cf_settled=float(cf["_cf_net"].sum()),
        cf_fees=float(cf["_cf_fee"].sum()), cf_gst=float(cf["_cf_gst"].sum()),
        eb_collected=float(eb_ok["_eb_amount"].sum()),
        cod_collected=float(sh["_collected"].sum()), cod_remitted=float(sh["_remitted"].sum()),
    )
    r.daily = {
        "Cashfree": _daily(cf, "_time", {"_cf_amount": "Collected", "_cf_net": "Settled"}),
        "Easebuzz": _daily(eb_ok, "_time", {"_eb_amount": "Collected"}),
        "Shipdelight COD": _daily(sh, "_time", {"_collected": "Collected", "_remitted": "Remitted"}),
    }

    # ----- exceptions -----
    order_cols = {"_order": "Order ID", "_payment": "Payment ID", "_paid": "Paid", "_created": "Created"}
    cf_m = _merge(prepaid, cf, "_payment", "_cf")
    cf_m["Variance"] = (cf_m["_paid_cf"] - cf_m["_cf_amount"]).round(2)
    eb_m = _merge(prepaid, eb_ok, "_payment", "_eb")
    eb_m["Variance"] = (eb_m["_paid"] - eb_m["_eb_amount"]).round(2)
    sh_m = _merge(cod, sh, "_order", "_ship")
    sh_m["Variance"] = (sh_m["_collected"] - sh_m["_paid"]).round(2)

    def off(m):  # matched, but the amounts differ (or one is unreadable)
        return m["_match"] & ~(m["Variance"].abs() <= tolerance)

    def without_order(df, orders_key, cols):
        return df.loc[~df["_key"].isin(orders_key.dropna()), list(cols)].rename(columns=cols)

    paid_keys = pd.concat([cf["_key"], eb_ok["_key"]]).dropna()
    r.exceptions = {
        "Prepaid orders without a payment": prepaid.loc[
            ~prepaid["_payment"].isin(paid_keys), list(order_cols)].rename(columns=order_cols),
        "Cashfree payments without an order": without_order(cf, prepaid["_payment"], {
            "_key": "Reference ID", "_cf_amount": "Collected", "_cf_net": "Settled", "_time": "Time"}),
        "Easebuzz payments without an order": without_order(eb_ok, prepaid["_payment"], {
            "_key": "Easebuzz ID", "_eb_amount": "Amount", "_time": "Time"}),
        "Cashfree amount differences": cf_m.loc[
            off(cf_m), ["_order", "_payment", "_paid_cf", "_cf_amount", "Variance", "_created"]
        ].rename(columns={**order_cols, "_paid_cf": "Order amount", "_cf_amount": "Collected"}),
        "Easebuzz amount differences": eb_m.loc[
            off(eb_m), ["_order", "_payment", "_paid", "_eb_amount", "Variance", "_created"]
        ].rename(columns={**order_cols, "_eb_amount": "Collected"}),
        "Easebuzz failed or refunded": eb.loc[
            eb["_bad"].astype(bool), ["_key", "_eb_amount", "_time"] + ([r.columns["Easebuzz"]["Status"]]
                                                          if r.columns["Easebuzz"]["Status"] else [])
        ].rename(columns={"_key": "Easebuzz ID", "_eb_amount": "Amount", "_time": "Time"}),
        "COD amount differences": sh_m.loc[
            off(sh_m), ["_order", "_paid", "_collected", "Variance"]
        ].rename(columns={"_order": "Order ID", "_paid": "Order amount", "_collected": "Collected"}),
        "COD orders not in Shipdelight": cod.loc[
            ~cod["_order"].isin(sh["_key"].dropna()), ["_order", "_paid"]
        ].rename(columns=order_cols),
        "Shipdelight rows without an order": without_order(sh, cod["_order"], {
            "_key": "Order ID", "_collected": "Collected", "_remitted": "Remitted"}),
    }
    if r.wiq_kind == "per-order":
        r.exceptions["COD orders not in WIQ"] = cod.loc[
            ~cod["_order"].isin(wiq["_key"].dropna()), ["_order", "_paid"]].rename(columns=order_cols)
        r.exceptions["WIQ rows without an order"] = without_order(wiq, o["_order"], {
            "_key": "Order ID", "_wiq_amount": "Amount", "_time": "Delivered"})
    return r


def exceptions_to_excel(exceptions: dict[str, pd.DataFrame]) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        summary = pd.DataFrame({"Check": list(exceptions), "Rows": [len(d) for d in exceptions.values()]})
        summary.to_excel(writer, sheet_name="Summary", index=False)
        for name, df in exceptions.items():
            df.to_excel(writer, sheet_name=name[:31], index=False)
    return buf.getvalue()
