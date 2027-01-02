import io
import sys
from pathlib import Path

import pandas as pd
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from recon import clean_key, exceptions_to_excel, load_workbook, parse_dt, reconcile, to_money


def workbook(month="June", **changes):
    sheets = {
        "orders": pd.DataFrame({
            "Payment ID": ["pg:1001", "pg:1002", None, None, "pg:1005"],
            "Platform Order ID": ["#A1", "#A2", "#A3", "#A4", "#A5"],
            "Payment Mode": ["Prepaid", "Prepaid", "COD", "Cash on Delivery", "Prepaid"],
            "Paid by Customer": [100, 200, 300, 400, 500],
            "Created Date": ["05/06/2025", "13/06/2025", "14/06/2025", "15/06/2025", "16/06/2025"],
        }),
        "cashfree": pd.DataFrame({
            "CashFree Reference Id": [1001, None, None],
            "Transaction Amount": [90, 50, 70],
            "Net Settlement Amount": [88, 49, 69],
            "Transaction Time": ["05/06/2025", "13/06/2025", "20/06/2025"],
        }),
        "easebuzz": pd.DataFrame({
            "Easebuzz ID": [1002, 9999, 1005],
            "Amount": [200, 77, 500],
            "Date of Transaction": ["13/06/2025"] * 3,
            "Status": ["success", "success", "unsuccessful"],
        }),
        "shipdelight": pd.DataFrame({
            "Orderno": ["A3"], "Collected Amount": [290], "Remitted Amount": [280],
            "Delivered Date": ["18/06/2025"],
        }),
        "wiq": pd.DataFrame({"Order ID": ["A4"], "Amount": [400], "Delivered Date": ["19/06/2025"]}),
    }
    sheets.update(changes)
    names = {
        "orders": "Order Level Data", "cashfree": f"CashFree Recon {month}",
        "easebuzz": f"Easebuzz Recon {month}", "shipdelight": "COD Recon Shipdelight",
        "wiq": f"COD Recon {month} WIQ",
    }
    buf = io.BytesIO()
    with pd.ExcelWriter(buf) as writer:
        for key, df in sheets.items():
            if df is not None:
                df.to_excel(writer, sheet_name=names[key], index=False)
    buf.seek(0)
    return buf


def run(**kwargs):
    return reconcile(load_workbook(workbook(**kwargs))[0])


def test_money():
    s = pd.Series(["₹1,234.50", "(500)", "Rs. 20", "INR 30", "\u00a07 ", "-", None])
    assert to_money(s).fillna(-1).tolist() == [1234.5, -500, 20, 30, 7, -1, -1]


def test_dates_are_day_first_and_iso_is_not_swapped():
    s = pd.Series(["05/06/2025", "13/06/2025", "2025-06-05 00:00:00", "5-Jun-2025", "2025-06-05T00:10:00+05:30", "junk", None])
    got = parse_dt(s).dt.strftime("%Y-%m-%d").tolist()
    assert got[:5] == ["2025-06-05", "2025-06-13", "2025-06-05", "2025-06-05", "2025-06-05"]
    assert pd.isna(got[5]) and pd.isna(got[6])


def test_keys():
    got = clean_key(pd.Series(["pg:12", "#A1", "1001.0", " x ", "nan", None]))
    assert got.fillna("BLANK").tolist() == ["12", "A1", "1001", "x", "BLANK", "BLANK"]


def test_totals():
    t = run().totals
    assert t["paid"] == 1500
    assert t["cf_collected"] == 210  # the two payments without an ID both count
    assert t["eb_collected"] == 277  # "unsuccessful" is not a success
    assert (t["cod_collected"], t["cod_remitted"], t["wiq_expected"]) == (290, 280, 400)


def test_exceptions():
    e = run().exceptions
    assert e["Prepaid orders without a payment"]["Order ID"].tolist() == ["A5"]
    assert e["Cashfree amount differences"]["Variance"].tolist() == [10]
    assert e["Easebuzz payments without an order"]["Easebuzz ID"].tolist() == ["9999"]
    assert e["Easebuzz failed or refunded"]["Easebuzz ID"].tolist() == ["1005"]
    assert e["COD amount differences"]["Variance"].tolist() == [-10]
    assert e["COD orders not in Shipdelight"]["Order ID"].tolist() == ["A4"]
    assert e["COD orders not in WIQ"]["Order ID"].tolist() == ["A3"]
    assert len(e["Cashfree payments without an order"]) == 2


def test_blank_ids_never_match_each_other():
    orders = pd.DataFrame({
        "Payment ID": [None], "Order ID": ["A1"], "Paid by Customer": [50], "Payment Mode": ["Prepaid"]})
    e = run(orders=orders).exceptions
    assert len(e["Prepaid orders without a payment"]) == 1
    assert e["Cashfree amount differences"].empty


def test_other_months_and_missing_sheets():
    assert run(month="July").totals["cf_collected"] == 210
    r = run(easebuzz=None, wiq=None, shipdelight=None, cashfree=None)
    assert r.totals["eb_collected"] == 0 and r.wiq_kind == "unknown"


def test_no_payment_mode_column():
    orders = pd.DataFrame({"Payment ID": ["1001"], "Order ID": ["A1"], "Paid by Customer": [90]})
    r = run(orders=orders)
    assert r.warnings and r.exceptions["Prepaid orders without a payment"].empty


def test_missing_order_columns_are_named():
    with pytest.raises(ValueError, match="Paid by Customer"):
        run(orders=pd.DataFrame({"Payment ID": ["1"], "Order ID": ["A"]}))


def test_header_below_a_title_and_wiq_batches():
    wiq = pd.DataFrame([["WIQ report", None], ["Id", "Net Settlement Amount"], [1, 10], [2, 15]])
    buf = workbook()
    from openpyxl import load_workbook as open_xlsx
    wb = open_xlsx(buf)
    ws = wb["COD Recon June WIQ"]
    ws.delete_rows(1, ws.max_row)
    for row in wiq.itertuples(index=False):
        ws.append(list(row))
    out = io.BytesIO()
    wb.save(out)
    r = reconcile(load_workbook(out)[0])
    assert r.wiq_kind == "batch" and r.totals["wiq_net"] == 25


def test_total_row_is_not_a_payment():
    cashfree = pd.DataFrame({
        "S.No": [1, 2, "Total"], "CashFree Reference Id": ["1001", None, None],
        "Transaction Amount": [90, 50, 140]})
    r = run(cashfree=cashfree)
    assert r.totals["cf_collected"] == 140
    assert "1 Cashfree rows have no ID" in r.warnings[0]


def test_export_opens():
    sheets = pd.read_excel(io.BytesIO(exceptions_to_excel(run().exceptions)), sheet_name=None)
    assert "Summary" in sheets and len(sheets) == 12
