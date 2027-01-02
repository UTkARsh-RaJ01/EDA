import streamlit as st

from recon import exceptions_to_excel, load_workbook, reconcile

st.set_page_config(page_title="Finance Reconciliation + EDA", layout="wide")
st.title("📊 Finance Reconciliation & Analytics Dashboard")


def rupees(value: float) -> str:
    return f"₹{value:,.2f}"


uploaded = st.file_uploader(
    "Upload the monthly Excel. It needs an 'Order Level Data' sheet, and sheets whose names "
    "contain CashFree, Easebuzz, Shipdelight and WIQ.",
    type=["xlsx"],
)
if not uploaded:
    st.info("Upload your workbook to begin.")
    st.stop()


@st.cache_data(show_spinner="Reading the workbook...", max_entries=3)
def read(file):
    return load_workbook(file)


try:
    frames, sheets = read(uploaded)
except Exception as e:
    st.error(f"❌ This file could not be read as an Excel workbook: {e}")
    st.stop()

if not sheets["orders"]:
    st.error("❌ No orders sheet found. Its name must contain 'Order Level'.")
    st.stop()
missing = [name for name, sheet in sheets.items() if sheet is None]
if missing:
    st.warning(f"⚠️ No sheet found for: {', '.join(missing)}. Their checks will look empty or unmatched.")

with st.sidebar:
    tolerance = st.number_input("Amount tolerance (₹)", min_value=0.0, value=1.0, step=0.5)

try:
    result = reconcile(frames, tolerance)
except ValueError as e:
    st.error(f"❌ {e}")
    st.stop()
for message in result.warnings:
    st.warning(f"⚠️ {message}")

totals = result.totals
st.subheader("📌 Key Metrics")
c1, c2, c3, c4 = st.columns(4)
c1.metric("Total Orders", f"{totals['orders']:,}")
c2.metric("Paid by Customers (Orders)", rupees(totals["paid"]))
c3.metric("Cashfree Collected", rupees(totals["cf_collected"]))
c4.metric("Cashfree Settled", rupees(totals["cf_settled"]))

c5, c6, c7, c8 = st.columns(4)
c5.metric("Easebuzz Collected (successful only)", rupees(totals["eb_collected"]))
c6.metric("Shipdelight COD Collected", rupees(totals["cod_collected"]))
c7.metric("Shipdelight COD Remitted", rupees(totals["cod_remitted"]))
if result.wiq_kind == "batch":
    c8.metric("WIQ Net Settlement (batches)", rupees(totals["wiq_net"]))
elif result.wiq_kind == "per-order":
    c8.metric("WIQ COD Expected", rupees(totals["wiq_expected"]))
    c8.caption(f"Delivered: {rupees(totals['wiq_delivered'])}")
st.caption(f"Cashfree fees {rupees(totals['cf_fees'])} + GST {rupees(totals['cf_gst'])}")

st.subheader("📈 Daily Trends")
for name, daily in result.daily.items():
    if len(daily):
        st.markdown(f"**{name}**")
        st.line_chart(daily)

st.subheader("🧩 Unmatched & Exceptions")
st.download_button(
    "⬇️ Download all exceptions (Excel)",
    exceptions_to_excel(result.exceptions),
    file_name="reconciliation_exceptions.xlsx",
)
tabs = st.tabs([f"{name} ({len(df)})" for name, df in result.exceptions.items()])
for tab, df in zip(tabs, result.exceptions.values()):
    with tab:
        if len(df):
            st.dataframe(df, hide_index=True)
        else:
            st.write("✅ Nothing to review.")
if result.wiq_kind != "per-order":
    st.caption("ℹ️ The WIQ sheet is not per-order, so its orders cannot be matched one by one.")

with st.sidebar:
    st.header("🔎 Column Mapping")
    st.caption("Detected automatically. Please check it against your Excel file.")
    for source, columns in result.columns.items():
        st.write(f"**{source}**", {name: col and str(col) for name, col in columns.items()})
