# Finance Reconciliation & Analytics Dashboard

A Streamlit dashboard that matches monthly orders against Cashfree, Easebuzz, Shipdelight (COD)
and WIQ (COD), and lists everything that does not add up.

```bash
pip install -r requirements.txt
streamlit run app.py
```

## The workbook

One `.xlsx` file per month. Sheets are found by keyword, so any month works:

| Sheet name contains | Needed columns |
| --- | --- |
| `Order Level` | Payment ID, Platform Order ID, Paid by Customer (Payment Mode recommended) |
| `CashFree` | CashFree Reference Id, Transaction Amount, Net Settlement Amount |
| `Easebuzz` | Easebuzz ID, Amount, Status |
| `Shipdelight` | Orderno, Collected Amount, Remitted Amount |
| `WIQ` | Net Settlement Amount (batches), or Order ID and Amount (one row per order) |

## How rows are treated

- Dates such as 05/06/2025 are read as 5 June.
- Payments that share an ID are counted once, using the latest row. Payments with no ID are all kept.
- Only successful Easebuzz payments count as collected.
- The sidebar shows which columns were detected. Check it before relying on the numbers.

## Tests

```bash
pip install pytest
pytest
```
