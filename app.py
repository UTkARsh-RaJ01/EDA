import streamlit as st
import pandas as pd
import numpy as np
from datetime import datetime

st.set_page_config(page_title="Finance Reconciliation + EDA", layout="wide")
st.title("📊 Finance Reconciliation & Analytics Dashboard")

AMOUNT_TOL = 1.00
DEDUPE_GATEWAYS = True

def to_money(s: pd.Series | None) -> pd.Series:
    if s is None:
        return pd.Series(dtype="float64")
    txt = (
        s.astype(str)
         .str.replace("\u00a0", " ", regex=False)
         .str.replace("₹", "", regex=False)
         .str.replace(",", "", regex=False)
         .str.strip()
    )
    txt = txt.str.replace(r"^\((.*)\)$", r"-\1", regex=True)
    return pd.to_numeric(txt, errors="coerce")

def parse_dt(series: pd.Series | None) -> pd.Series:
    if series is None:
        return pd.Series(dtype="datetime64[ns]")
    return pd.to_datetime(series, errors="coerce", dayfirst=False, infer_datetime_format=True)

def strip_hash(series: pd.Series) -> pd.Series:
    return series.astype(str).str.replace("#", "", regex=False).str.strip()

def strip_pg(series: pd.Series) -> pd.Series:
    return series.astype(str).str.replace("pg:", "", regex=False).str.strip()

def pick_col(df: pd.DataFrame, candidates: list[str]) -> str | None:
    if df is None or df.empty:
        return None
    lc = {c.lower().strip(): c for c in df.columns}
    for cand in candidates:
        hit = lc.get(cand.lower().strip())
        if hit is not None:
            return hit
    return None

def pick_col_fuzzy(df: pd.DataFrame, must_contain: list[str]) -> str | None:
    if df is None or df.empty:
        return None
    def norm(s: str) -> str:
        return " ".join(s.lower().split())
    for c in df.columns:
        nc = norm(c)
        if all(tok in nc for tok in must_contain):
            return c
    return None

def read_table_by_header(xls: pd.ExcelFile, sheet: str, header_markers: list[list[str]]) -> pd.DataFrame:
    raw = pd.read_excel(xls, sheet_name=sheet, header=None, dtype=str)
    header_row = None
    for i in range(len(raw)):
        row_vals = [str(x) for x in raw.iloc[i].tolist()]
        row_lc = [x.lower().strip() for x in row_vals]
        for group in header_markers:
            if all(m.lower().strip() in row_lc for m in group):
                header_row = i
                break
        if header_row is not None:
            break
    if header_row is None:
        df = pd.read_excel(xls, sheet_name=sheet)
    else:
        df = raw.iloc[header_row+1:].copy()
        df.columns = raw.iloc[header_row].tolist()
        df = df.dropna(axis=0, how="all").dropna(axis=1, how="all")
        if len(df) and df.iloc[0].equals(pd.Series(df.columns, index=df.columns)):
            df = df.iloc[1:].copy()
    return df

uploaded = st.file_uploader(
    "Upload the monthly Excel (tabs: Order Level Data, CashFree Recon June, Easebuzz Recon June, COD Recon Shipdelight, COD Recon June WIQ)",
    type=["xlsx"]
)
if not uploaded:
    st.info("Upload your workbook to begin.")
    st.stop()

xls = pd.ExcelFile(uploaded)
st.success(f"✅ Sheets detected: {xls.sheet_names}")

orders = pd.read_excel(xls, "Order Level Data")

cashfree = read_table_by_header(
    xls, "CashFree Recon June",
    header_markers=[
        ["CashFree Reference Id", "Event Amount"],
        ["Transaction Amount", "Settlement Date"],
        ["CashFree Reference Id"],
    ],
)

easebuzz = read_table_by_header(
    xls, "Easebuzz Recon June",
    header_markers=[
        ["Easebuzz ID", "Amount"],
        ["Easebuzz ID", "Date of Transaction"],
        ["Easebuzz ID"],
    ],
)

cod_ship = pd.read_excel(xls, "COD Recon Shipdelight")

wiq_raw = read_table_by_header(
    xls, "COD Recon June WIQ",
    header_markers=[
        ["Id","Total Transaction Amount","Net Settlement Amount"],
        ["Net Settlement Amount"],
        ["Order ID","Amount"],
    ],
)

o_payid      = pick_col(orders, ["Payment ID","payment_id"])
o_platid     = pick_col(orders, ["Platform Order ID","Platform Order Id","Order ID","Platform ID"])
o_mode       = pick_col(orders, ["Payment Mode","Mode"])
o_paid       = pick_col(orders, ["Paid by Customer","Paid Amount","Grand Total"])
o_created    = pick_col(orders, ["Created Date & Time (IST)","Created Date","Created At","Created"])
o_tags       = pick_col(orders, ["Order Tags","Tags"])
o_utmcontent = pick_col(orders, ["UTM Content"])

o_paid_cf_basis_col = None
if o_utmcontent:
    cols = list(orders.columns)
    try:
        idx = cols.index(o_utmcontent)
        if idx + 1 < len(cols):
            o_paid_cf_basis_col = cols[idx + 1]
    except ValueError:
        o_paid_cf_basis_col = None

if not all([o_payid, o_platid, o_paid]):
    st.error("❌ Orders must contain Payment ID, Platform Order ID/Order ID, and Paid by Customer.")
    st.stop()

orders["_payment_id"]  = strip_pg(orders[o_payid])
orders["_platform_id"] = strip_hash(orders[o_platid])
orders["_paid"]        = to_money(orders[o_paid])
orders["_paid_cf_basis"] = to_money(orders[o_paid_cf_basis_col]) if o_paid_cf_basis_col else orders["_paid"]
orders["_created"]     = parse_dt(orders[o_created]) if o_created else pd.NaT

if o_tags:
    orders["_pg_from_tags"] = (
        orders[o_tags].astype(str)
        .str.extract(r"pg:([\w-]+)", expand=False)
        .fillna("")
        .str.strip()
    )
else:
    orders["_pg_from_tags"] = ""

orders["_payment_id_best"] = orders["_payment_id"].astype(str).str.strip()
needs_fallback = (orders["_payment_id_best"] == "") | orders["_payment_id_best"].isin(["nan", "None"])
orders.loc[needs_fallback & (orders["_pg_from_tags"] != ""), "_payment_id_best"] = orders.loc[needs_fallback, "_pg_from_tags"]

is_cod = orders[o_mode].astype(str).str.upper().str.contains(r"\bCOD\b|CASH\s*ON\s*DELIVERY", regex=True, na=False) if o_mode else False
prepaid_orders = orders.loc[~is_cod].copy()
cod_orders     = orders.loc[ is_cod].copy()

cf_join  = pick_col(cashfree, [
    "CashFree Reference Id","Cashfree Reference Id","CashFree Reference ID",
    "Payment ID","payment_id","Reference ID","CashFree Reference"
])
cf_amt   = pick_col(cashfree, ["Transaction Amount","Event Amount","Amount","Total Amount"])
cf_net   = pick_col(cashfree, ["Net Settlement Amount","Event Settlement Amount","Net Settlement","Settled Amount"])
cf_time  = pick_col(cashfree, ["Transaction Time","Event Time","Processed On","Settlement Date"])
cf_fee   = pick_col(cashfree, ["Transaction Service Charge","Service Charge","Service Fee"])
cf_gst   = pick_col(cashfree, ["Txn ST/GST","GST","Tax"])

cashfree["_cf_amount"] = to_money(cashfree[cf_amt]) if cf_amt else 0.0
cashfree["_cf_net"]    = to_money(cashfree[cf_net]) if cf_net else 0.0
cashfree["_cf_time"]   = parse_dt(cashfree[cf_time]) if cf_time else pd.NaT
cashfree["_cf_fee"]    = to_money(cashfree[cf_fee]) if cf_fee else 0.0
cashfree["_cf_gst"]    = to_money(cashfree[cf_gst]) if cf_gst else 0.0

if DEDUPE_GATEWAYS and cf_join:
    if cf_time:
        cashfree = cashfree.sort_values("_cf_time").drop_duplicates(subset=[cf_join], keep="last")
    else:
        cashfree = cashfree.drop_duplicates(subset=[cf_join], keep="last")

eb_join   = pick_col(easebuzz, ["Easebuzz ID","Payment ID","payment_id","Reference ID"])
eb_amt    = pick_col(easebuzz, ["Amount","Total Amount"])
eb_time   = pick_col(easebuzz, ["Date of Transaction","Date","Txn Date"])
eb_status = pick_col(easebuzz, ["Status","Payment Status","Txn Status","Transaction Status"])

easebuzz["_eb_amount"] = to_money(easebuzz[eb_amt]) if eb_amt else 0.0
easebuzz["_eb_time"]   = parse_dt(easebuzz[eb_time]) if eb_time else pd.NaT
if eb_status:
    eb_status_txt = easebuzz[eb_status].astype(str).str.lower().str.strip()
    eb_is_success = eb_status_txt.str.contains("success|captured|settled", regex=True)
    eb_is_bad     = eb_status_txt.str.contains("failed|bounce|bounced|cancel|void|chargeback|refund", regex=True)
else:
    eb_is_success = pd.Series(True, index=easebuzz.index)
    eb_is_bad     = pd.Series(False, index=easebuzz.index)

easebuzz["_eb_success"] = eb_is_success
easebuzz["_eb_bad"]     = eb_is_bad

if DEDUPE_GATEWAYS and eb_join:
    if eb_time:
        easebuzz = easebuzz.sort_values("_eb_time").drop_duplicates(subset=[eb_join], keep="last")
    else:
        easebuzz = easebuzz.drop_duplicates(subset=[eb_join], keep="last")

ship_key   = pick_col(cod_ship, ["Orderno","Platform Order ID","Order ID"])
ship_coll  = pick_col(cod_ship, ["Collected Amount","Collected","Amount"])
ship_rem   = pick_col(cod_ship, ["Remitted Amount","Remitted","Net Remittance","Settlement Amount","Paid Amount"])
ship_date  = pick_col(cod_ship, ["Delivered Date","Delivery Date","Delivered"])

cod_ship["_collected"] = to_money(cod_ship[ship_coll]) if ship_coll else 0.0
cod_ship["_remitted"]  = to_money(cod_ship[ship_rem])  if ship_rem  else 0.0
cod_ship["_delivered"] = parse_dt(cod_ship[ship_date]) if ship_date else pd.NaT
cod_ship["_ship_key_norm"] = strip_hash(cod_ship[ship_key].astype(str)).str.strip() if ship_key else ""

wiq_kind = "unknown"
wiq_net_col = pick_col(wiq_raw, ["Net Settlement Amount","Net Settlement","Settlement Amount"])
if not wiq_net_col:
    wiq_net_col = pick_col_fuzzy(wiq_raw, ["net","settlement","amount"])

if wiq_net_col:
    wiq_kind = "batch"
    wiq_raw["_wiq_net"] = to_money(wiq_raw[wiq_net_col])
    wiq_settle_dt = pick_col(wiq_raw, ["Settlement Date","Processed On"])
    wiq_raw["_wiq_settle_dt"] = parse_dt(wiq_raw[wiq_settle_dt]) if wiq_settle_dt else pd.NaT
else:
    wiq_order_col = pick_col(wiq_raw, ["Order ID","Platform Order ID","Orderno"])
    wiq_amt_col   = pick_col(wiq_raw, ["Amount","Collected Amount"])
    wiq_deliv_col = pick_col(wiq_raw, ["Delivered Date","Delivery Date"])
    if wiq_order_col and wiq_amt_col:
        wiq_kind = "per-order"
        wiq_raw["_wiq_order"]     = strip_hash(wiq_raw[wiq_order_col].astype(str))
        wiq_raw["_wiq_amount"]    = to_money(wiq_raw[wiq_amt_col])
        wiq_raw["_wiq_delivered"] = parse_dt(wiq_raw[wiq_deliv_col]) if wiq_deliv_col else pd.NaT

if cf_join:
    cf_merge = prepaid_orders.merge(
        cashfree, left_on="_payment_id_best", right_on=cf_join, how="left", suffixes=("", "_cf")
    )
    cf_merge["_match_cf"] = ~cf_merge[cf_join].isna()
    paid_basis = cf_merge["_paid_cf_basis"] if "_paid_cf_basis" in cf_merge else cf_merge["_paid"]
    cf_merge["_var_vs_txn"] = (paid_basis - cf_merge["_cf_amount"]).round(2)
    cf_merge["_var_vs_net"] = (paid_basis - cf_merge["_cf_net"]).round(2)
    cf_merge["_ok_vs_txn"]  = cf_merge["_var_vs_txn"].abs() <= AMOUNT_TOL
    cf_merge["_ok_vs_net"]  = cf_merge["_var_vs_net"].abs() <= AMOUNT_TOL
else:
    cf_merge = prepaid_orders.copy()
    cf_merge["_match_cf"]   = False
    cf_merge["_var_vs_txn"] = np.nan
    cf_merge["_var_vs_net"] = np.nan
    cf_merge["_ok_vs_txn"]  = False
    cf_merge["_ok_vs_net"]  = False

if eb_join:
    easebuzz_success = easebuzz.loc[easebuzz["_eb_success"]].copy()
    eb_merge = prepaid_orders.merge(
        easebuzz_success, left_on="_payment_id_best", right_on=eb_join, how="left", suffixes=("", "_eb")
    )
    eb_merge["_match_eb"]   = ~eb_merge[eb_join].isna()
    eb_merge["_var_vs_txn"] = (eb_merge["_paid"] - eb_merge["_eb_amount"]).round(2)
    eb_merge["_ok_vs_txn"]  = eb_merge["_var_vs_txn"].abs() <= AMOUNT_TOL
else:
    eb_merge = prepaid_orders.copy()
    eb_merge["_match_eb"]   = False
    eb_merge["_var_vs_txn"]  = np.nan
    eb_merge["_ok_vs_txn"]   = False

if ship_key:
    ship_merge = cod_orders.merge(
        cod_ship, left_on="_platform_id", right_on="_ship_key_norm", how="left", suffixes=("", "_ship")
    )
    ship_merge["_var_cod"] = (ship_merge["_collected"] - ship_merge["_paid"]).round(2)
    ship_merge["_ok_cod"]  = ship_merge["_var_cod"].abs() <= AMOUNT_TOL
else:
    ship_merge = cod_orders.copy()
    ship_merge["_var_cod"] = np.nan
    ship_merge["_ok_cod"]  = False

total_orders         = len(orders)
total_paid_customers = float(orders["_paid"].sum())
cf_collected_total   = float(cashfree["_cf_amount"].sum()) if len(cashfree) else 0.0
cf_settled_total     = float(cashfree["_cf_net"].sum())    if len(cashfree) else 0.0
cf_fees_total        = float(cashfree["_cf_fee"].sum())    if len(cashfree) else 0.0
cf_gst_total         = float(cashfree["_cf_gst"].sum())    if len(cashfree) else 0.0
eb_collected_total   = float(easebuzz.loc[easebuzz["_eb_success"], "_eb_amount"].sum()) if len(easebuzz) else 0.0
cod_collected_total  = float(cod_ship["_collected"].sum()) if len(cod_ship)  else 0.0
cod_remitted_total   = float(cod_ship["_remitted"].sum())  if len(cod_ship)  else 0.0
wiq_net_total        = float(wiq_raw["_wiq_net"].sum())        if wiq_kind=="batch"    else 0.0
wiq_expected_total   = float(wiq_raw["_wiq_amount"].sum())     if wiq_kind=="per-order" else 0.0
wiq_delivered_total  = (
    float(wiq_raw.loc[wiq_raw["_wiq_delivered"].notna(), "_wiq_amount"].sum())
    if wiq_kind=="per-order" and "_wiq_delivered" in wiq_raw
    else 0.0
)

st.subheader("📌 Key Metrics")
c1, c2, c3, c4 = st.columns(4)
c1.metric("Total Orders", f"{total_orders:,}")
c2.metric("Paid by Customers (Orders)", f"₹{total_paid_customers:,.2f}")
c3.metric("Cashfree: Collected → Settled", f"₹{cf_collected_total:,.2f}", delta=f"Settled ₹{cf_settled_total:,.2f}")
c4.metric("COD Shipdelight: Collected → Remitted", f"₹{cod_collected_total:,.2f}", delta=f"Remitted ₹{cod_remitted_total:,.2f}")

c5, c6 = st.columns(2)
c5.metric("Easebuzz Collected (SUCCESS only)", f"₹{eb_collected_total:,.2f}")
if wiq_kind == "batch":
    c6.metric("WIQ Net Settlement (batches)", f"₹{wiq_net_total:,.2f}")
elif wiq_kind == "per-order":
    c6.metric("WIQ COD Expected (per-order)", f"₹{wiq_expected_total:,.2f}")
    st.metric("WIQ Delivered (per-order)", f"₹{wiq_delivered_total:,.2f}")

st.subheader("📈 Daily Trends")
if "_cf_time" in cashfree and cashfree["_cf_time"].notna().any():
    cf_daily = (
        cashfree.assign(day=cashfree["_cf_time"].dt.date)
        .groupby("day", as_index=False)[["_cf_amount","_cf_net"]]
        .sum().rename(columns={"_cf_amount":"Collected","_cf_net":"Settled"})
        .sort_values("day")
    )
    st.line_chart(cf_daily.set_index("day"))

if "_eb_time" in easebuzz and easebuzz["_eb_time"].notna().any():
    eb_daily = (
        easebuzz.loc[easebuzz["_eb_success"]]
               .assign(day=lambda d: d["_eb_time"].dt.date)
               .groupby("day", as_index=False)["_eb_amount"].sum()
               .rename(columns={"_eb_amount":"Collected"})
               .sort_values("day")
    )
    if len(eb_daily):
        st.bar_chart(eb_daily.set_index("day"))

if "_delivered" in cod_ship and cod_ship["_delivered"].notna().any():
    ship_daily = (
        cod_ship.assign(day=cod_ship["_delivered"].dt.date)
        .groupby("day", as_index=False)[["_collected","_remitted"]]
        .sum().rename(columns={"_collected":"Collected","_remitted":"Remitted"})
        .sort_values("day")
    )
    st.line_chart(ship_daily.set_index("day"))

st.subheader("🧩 Unmatched & Exceptions")

if "_match_cf" in cf_merge:
    unmatched_cf_ids = cf_merge.loc[
        ~cf_merge["_match_cf"] | (~cf_merge["_ok_vs_txn"]),
        [o_payid, o_platid, "_paid_cf_basis", "_cf_amount", "_var_vs_txn", "_created"]
    ]
else:
    unmatched_cf_ids = pd.DataFrame()

if eb_join:
    eb_success = easebuzz.loc[easebuzz["_eb_success"]].copy()
    eb_txn_wo_order = eb_success.loc[
        ~eb_success[eb_join].astype(str).isin(prepaid_orders["_payment_id_best"]),
        [eb_join, "_eb_amount", "_eb_time"]
    ]
else:
    eb_txn_wo_order = pd.DataFrame()

eb_non_success = easebuzz.loc[easebuzz["_eb_bad"], [eb_join, eb_status, "_eb_amount", "_eb_time"]] if eb_status and eb_join else pd.DataFrame()

cf_txn_wo = cashfree.loc[
    ~cashfree[cf_join].astype(str).isin(prepaid_orders["_payment_id_best"]),
    [cf_join, "_cf_amount", "_cf_net", "_cf_time"]
] if cf_join else pd.DataFrame()

cf_amt_var = cf_merge.loc[
    cf_merge["_match_cf"] & ~cf_merge["_ok_vs_txn"],
    [o_payid, o_platid, "_paid_cf_basis", "_cf_amount", "_var_vs_txn", "_created"]
] if "_ok_vs_txn" in cf_merge else pd.DataFrame()

eb_amt_var = eb_merge.loc[
    eb_merge["_match_eb"] & ~eb_merge["_ok_vs_txn"],
    [o_payid, o_platid, "_paid", "_eb_amount", "_var_vs_txn", "_created"]
] if "_ok_vs_txn" in eb_merge else pd.DataFrame()

ship_rows_wo_order = cod_ship.loc[
    ~cod_ship["_ship_key_norm"].isin(cod_orders["_platform_id"].astype(str)),
    [ship_key, "_collected", "_remitted"]
] if ship_key and not cod_orders.empty else pd.DataFrame()

cod_orders_wo_ship = cod_orders.loc[
    ~cod_orders["_platform_id"].isin(cod_ship["_ship_key_norm"]),
    [o_platid, "_paid"]
] if ship_key and not cod_orders.empty else pd.DataFrame()

if wiq_kind == "per-order":
    wiq_orders_norm = wiq_raw["_wiq_order"].astype(str)
    wiq_wo_order = wiq_raw.loc[~wiq_orders_norm.isin(orders["_platform_id"]), ["_wiq_order","_wiq_amount","_wiq_delivered"]]
    cod_orders_wo_wiq = cod_orders.loc[~cod_orders["_platform_id"].isin(wiq_orders_norm), [o_platid, "_paid"]]
else:
    wiq_wo_order = pd.DataFrame()
    cod_orders_wo_wiq = pd.DataFrame()

tab2, tab3, tab4, tab5, tab6, tab7, tab8, tab9, tab10 = st.tabs([
    "Easebuzz (SUCCESS) txns w/o Order",
    "Cashfree txns w/o Order",
    "Prepaid: CF amount variance > tol (UTM+1 col)",
    "Prepaid: EB amount variance > tol",
    "Easebuzz non-success (failed/bounced/cancelled)",
    "COD orders w/o Shipdelight row",
    "Shipdelight rows w/o Order",
    "WIQ rows w/o Order",
    "COD orders w/o WIQ row",
])


with tab2:
    st.write(eb_txn_wo_order if len(eb_txn_wo_order) else "✅ All successful Easebuzz txns map to orders.")
with tab3:
    st.write(cf_txn_wo if len(cf_txn_wo) else "✅ No Cashfree transactions without orders.")
with tab4:
    st.write(cf_amt_var if len(cf_amt_var) else f"✅ No Cashfree variances beyond ₹{AMOUNT_TOL:.2f}.")
with tab5:
    st.write(eb_amt_var if len(eb_amt_var) else f"✅ No Easebuzz variances beyond ₹{AMOUNT_TOL:.2f}.")
with tab6:
    st.write(eb_non_success if len(eb_non_success) else "✅ No non-success Easebuzz rows.")
with tab7:
    st.write(cod_orders_wo_ship if len(cod_orders_wo_ship) else "✅ All COD orders appear in Shipdelight.")
with tab8:
    st.write(ship_rows_wo_order if len(ship_rows_wo_order) else "✅ All Shipdelight rows map to orders.")
with tab9:
    st.write(wiq_wo_order if len(wiq_wo_order) else ("✅ All WIQ rows map to orders." if wiq_kind=="per-order" else "ℹ️ WIQ tab is not per-order."))
with tab10:
    st.write(cod_orders_wo_wiq if len(cod_orders_wo_wiq) else ("✅ All COD orders appear in WIQ sheet." if wiq_kind=="per-order" else "ℹ️ WIQ tab is not per-order."))

with st.sidebar:
    st.header("🔎 Column Mapping (detected — verify against Excel)")
    st.caption(f"Amount tolerance = ₹{AMOUNT_TOL:.2f} | Dedupe gateways = {DEDUPE_GATEWAYS}")
    st.write("**Orders**", {
        "Payment ID": o_payid,
        "Platform Order ID": o_platid,
        "Payment Mode": o_mode,
        "Paid by Customer (KPI)": o_paid,
        "Created": o_created,
        "UTM Content": o_utmcontent,
        "CF Basis (UTM+1)": o_paid_cf_basis_col,
        "Order Tags (pg:#### fallback)": o_tags,
    })
    st.write("**Cashfree (transaction detail)**", {
        "Join Key (matches Payment ID)": cf_join,
        "Txn Amount (collected)": cf_amt,
        "Net Settlement (to bank)": cf_net,
        "Time column": cf_time,
        "Service Fee": cf_fee,
        "GST": cf_gst,
    })
    st.write("**Easebuzz**", {
        "Join Key (matches Payment ID)": eb_join,
        "Amount": eb_amt,
        "Time column": eb_time,
        "Status": eb_status,
        "We reconcile SUCCESS only": True,
    })
    st.write("**Shipdelight (COD)**", {
        "Join Key (matches Platform Order ID)": ship_key,
        "Normalized key used": "_ship_key_norm",
        "Collected": ship_coll,
        "Remitted": ship_rem,
        "Delivered": ship_date,
    })
    st.write("**WIQ**", {
        "Detected Type": wiq_kind,
        "Net Settlement Column (if batch)": wiq_net_col if wiq_net_col else None,
        "Per-order Order Column (if per-order)": pick_col(wiq_raw, ["Order ID","Platform Order ID","Orderno"]),
        "Per-order Amount Column (if per-order)": pick_col(wiq_raw, ["Amount","Collected Amount"]),
        "Per-order Delivered Column (if per-order)": pick_col(wiq_raw, ["Delivered Date","Delivery Date"]),
    })
