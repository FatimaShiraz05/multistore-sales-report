"""Streamlit demo for the Multi-Store Sales Report.

Runs the real report.py on the fictional sample files in data/, so every
number on the page comes from the same code that builds the Excel file.
    streamlit run app.py
"""
import tempfile
from pathlib import Path

import altair as alt
import pandas as pd
import streamlit as st

import report

DATA = Path(__file__).parent / "data"
REPO = "https://github.com/FatimaShiraz05/multistore-sales-report"

st.set_page_config(page_title="Multi-Store Sales Report", page_icon="📊", layout="wide")


@st.cache_data(show_spinner="Cleaning 3 exports and building the report...")
def run_report():
    with tempfile.TemporaryDirectory() as tmp:
        out = Path(tmp) / "Sales_Report.xlsx"
        result = report.build(DATA, out)
        clean = pd.read_excel(out, sheet_name="Clean Data")
        return result["kpis"], result["issues"], clean, out.read_bytes()


@st.cache_data
def raw_file(name: str) -> pd.DataFrame:
    path = DATA / name
    return pd.read_excel(path, dtype=str) if path.suffix == ".xlsx" else pd.read_csv(path, dtype=str)


kpis, issues, clean, xlsx = run_report()
done = clean[clean["status"] == "Completed"]

st.title("📊 Multi-Store Sales Report")
st.write("Three messy exports (**Shopify, Daraz, WooCommerce**) become one clean report. "
         "Rows that cannot be trusted are listed with a reason, never silently dropped.")
st.caption("Demo with fictional sample data. Amounts are in PKR.")

c1, c2, c3, c4 = st.columns(4)
c1.metric("Net revenue (PKR)", f"{kpis['Net revenue (completed orders, PKR)']:,.0f}")
c2.metric("Completed orders", f"{kpis['Completed orders']:,}")
c3.metric("Clean rows", f"{len(clean):,}")
c4.metric("Rows set aside", f"{len(issues):,}")

st.download_button("⬇️ Download the Excel report", xlsx, file_name="Sales_Report.xlsx",
                   mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

tab1, tab2, tab3, tab4 = st.tabs(["📈 Sales", "🧹 Before and after", "⚠️ Data issues", "📄 Clean data"])

with tab1:
    colors = alt.Scale(domain=list(report.CHANNEL_COLORS), range=list(report.CHANNEL_COLORS.values()))
    monthly = done.groupby(["month", "channel"], as_index=False)["revenue"].sum()
    st.subheader("Monthly revenue by channel")
    st.altair_chart(
        alt.Chart(monthly).mark_bar().encode(
            x=alt.X("month:N", title="Month", axis=alt.Axis(labelAngle=0)),
            y=alt.Y("revenue:Q", title="Revenue (PKR)", axis=alt.Axis(format="~s")),
            color=alt.Color("channel:N", title="Channel", scale=colors),
            tooltip=["month", "channel", alt.Tooltip("revenue:Q", format=",.0f")]),
        width="stretch")
    left, right = st.columns(2)
    for box, col, title in ((left, "product", "Revenue by product"), (right, "city", "Revenue by city")):
        data = done.groupby(col, as_index=False)["revenue"].sum()
        box.subheader(title)
        box.altair_chart(
            alt.Chart(data).mark_bar(color="#2E75B6").encode(
                x=alt.X("revenue:Q", title="Revenue (PKR)", axis=alt.Axis(format="~s")),
                y=alt.Y(f"{col}:N", sort="-x", title=None, axis=alt.Axis(labelLimit=200)),
                tooltip=[col, alt.Tooltip("revenue:Q", format=",.0f")]),
            width="stretch")

with tab2:
    channel = st.selectbox("Channel", list(report.CHANNELS))
    cfg = report.CHANNELS[channel]
    st.markdown(f"**Before:** `{cfg['file']}`, exactly as exported")
    st.dataframe(raw_file(cfg["file"])[list(cfg["columns"])].head(15), hide_index=True, width="stretch")
    st.markdown("**After:** one standard format, each row linked to its source row")
    after = clean[clean["channel"] == channel].sort_values("source_row").head(15)
    st.dataframe(after[["source_row", "order_id", "order_date", "product", "qty", "unit_price", "city", "status"]],
                 column_config={"order_date": st.column_config.DateColumn("order_date", format="YYYY-MM-DD")},
                 hide_index=True, width="stretch")

with tab3:
    st.write(f"**{len(issues)} rows** were not used in any total. Each one shows the file, the row number and the reason.")
    st.dataframe(issues[["channel", "file", "row", "order_id", "reason"]], hide_index=True, width="stretch")

with tab4:
    st.dataframe(clean, hide_index=True, width="stretch",
                 column_config={"order_date": st.column_config.DateColumn("order_date", format="YYYY-MM-DD")})

st.divider()
st.caption(f"Built by Fatima Shiraz · Python, pandas, XlsxWriter, Streamlit · [Code on GitHub]({REPO})")
