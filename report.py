"""Combine order exports from Shopify, Daraz and WooCommerce into one clean
Excel sales report.

Every channel exports differently (column names, date style, "Rs. 1,800" vs
"PKR 1800.00", "LHR" vs "Lahore", "paid" vs "Delivered"). This script maps each
one to a single schema, validates every row, and never drops data silently:
any row it can't trust goes to the "Data Issues" sheet with file, row number
and reason.

Usage:
    python report.py                       # reads ./data, writes Sales_Report.xlsx
    python report.py --data in --out x.xlsx
"""
from __future__ import annotations

import argparse
import re
from pathlib import Path

import pandas as pd

# ---------------------------------------------------------------- config
CATALOG = {"Wireless Mouse", "Mechanical Keyboard", "USB-C Hub", "Laptop Stand",
           "Bluetooth Earbuds", "Phone Charger 25W", "Webcam 1080p", "Power Bank 20000mAh"}
CITY_ALIASES = {"lhr": "Lahore", "khi": "Karachi", "isb": "Islamabad",
                "rwp": "Rawalpindi", "pindi": "Rawalpindi"}

# One entry per channel: file, source column -> standard column, how to read
# its dates (explicit formats avoid 03/07 being read as March 7th), statuses.
CHANNELS = {
    "Shopify": dict(
        file="shopify_orders.csv",
        columns={"Name": "order_id", "Created at": "order_date", "Lineitem name": "product",
                 "Lineitem quantity": "qty", "Lineitem price": "unit_price",
                 "Shipping City": "city", "Financial Status": "status"},
        date_format="%Y-%m-%d %H:%M:%S %z",
        status={"paid": "Completed", "voided": "Cancelled", "refunded": "Returned"}),
    "Daraz": dict(
        file="daraz_orders.xlsx",
        columns={"Order Number": "order_id", "Order Date": "order_date", "Item Name": "product",
                 "Qty": "qty", "Unit Price": "unit_price", "City": "city", "Status": "status"},
        date_format="%d %b %Y",
        status={"delivered": "Completed", "canceled": "Cancelled", "returned": "Returned"}),
    "WooCommerce": dict(
        file="woocommerce_orders.csv",
        columns={"order_id": "order_id", "date": "order_date", "product": "product",
                 "quantity": "qty", "price": "unit_price", "billing_city": "city",
                 "status": "status"},
        date_format="%d/%m/%Y",
        status={"completed": "Completed", "cancelled": "Cancelled", "refunded": "Returned"}),
}
CHANNEL_COLORS = {"Shopify": "#2E75B6", "Daraz": "#F4B183", "WooCommerce": "#A9D18E"}
STD_COLS = ["order_id", "order_date", "product", "qty", "unit_price", "city", "status"]


# ---------------------------------------------------------------- cleaning helpers
def norm_product(v) -> str | None:
    if pd.isna(v) or not str(v).strip():
        return None
    key = re.sub(r"[\s\-_]+", " ", str(v)).strip().lower()
    for name in CATALOG:
        if re.sub(r"[\s\-_]+", " ", name).lower() == key:
            return name
    return str(v).strip()  # unknown - flagged later


def norm_city(v) -> str | None:
    if pd.isna(v) or not str(v).strip():
        return None
    s = str(v).strip()
    return CITY_ALIASES.get(s.lower(), s.title())


def parse_money(v) -> float | None:
    """'Rs. 1,800' / 'PKR 1800.00' / 1800 -> 1800.0; anything else -> None."""
    if pd.isna(v):
        return None
    m = re.search(r"\d[\d,]*(?:\.\d+)?", str(v))
    return float(m.group().replace(",", "")) if m else None


def parse_qty(v) -> float | None:
    try:
        q = float(v)
    except (TypeError, ValueError):
        return None
    return q


# ---------------------------------------------------------------- load + validate
def load_channel(name: str, cfg: dict, data_dir: Path) -> tuple[pd.DataFrame, list[dict]]:
    path = data_dir / cfg["file"]
    raw = (pd.read_excel(path, dtype=str) if path.suffix == ".xlsx"
           else pd.read_csv(path, dtype=str, keep_default_na=False, na_values=[""]))
    missing = set(cfg["columns"]) - set(raw.columns)
    if missing:
        raise SystemExit(f"{path.name}: expected columns not found: {sorted(missing)}")

    df = raw[list(cfg["columns"])].rename(columns=cfg["columns"])
    df["source_row"] = df.index + 2        # row number as seen in Excel (header = 1)
    issues: list[dict] = []

    def flag(row, category, reason):
        issues.append({"channel": name, "file": path.name, "row": int(row.source_row),
                       "order_id": row.order_id if pd.notna(row.order_id) else "",
                       "category": category, "reason": reason})

    keep = []
    first_seen: dict[tuple, int] = {}
    for row in df.itertuples(index=False):
        values = tuple(getattr(row, c) for c in STD_COLS)
        if all(pd.isna(v) or not str(v).strip() for v in values):
            flag(row, "blank", "Blank row"); continue
        if values in first_seen:
            flag(row, "duplicate", f"Exact duplicate of row {first_seen[values]}"); continue
        first_seen[values] = row.source_row

        date = pd.to_datetime(row.order_date, format=cfg["date_format"], errors="coerce")
        qty, price = parse_qty(row.qty), parse_money(row.unit_price)
        product = norm_product(row.product)
        status = cfg["status"].get(str(row.status).strip().lower())

        if pd.isna(date):
            flag(row, "bad_date", f"Invalid or missing date: {row.order_date!r}"); continue
        if pd.isna(row.qty) or str(row.qty).strip() == "":
            flag(row, "missing_qty", "Missing quantity"); continue
        if qty is None or qty <= 0 or qty != int(qty):
            flag(row, "bad_qty", f"Invalid quantity: {row.qty!r}"); continue
        if price is None or price <= 0:
            flag(row, "bad_price", f"Invalid or missing price: {row.unit_price!r}"); continue
        if product not in CATALOG:
            flag(row, "unknown_product",
                 f"Product not in catalogue: {row.product!r}" if product else "Missing product")
            continue
        if status is None:
            flag(row, "unknown_status", f"Unrecognised status: {row.status!r}"); continue

        keep.append({"channel": name, "order_id": str(row.order_id).lstrip("#"),
                     "order_date": date.tz_localize(None) if date.tzinfo else date,
                     "product": product, "qty": int(qty), "unit_price": price,
                     "city": norm_city(row.city) or "Unknown", "status": status,
                     "source_file": path.name, "source_row": int(row.source_row)})
    return pd.DataFrame(keep), issues


# ---------------------------------------------------------------- report
def build(data_dir: Path, out: Path) -> dict:
    frames, issues = [], []
    for name, cfg in CHANNELS.items():
        df, iss = load_channel(name, cfg, data_dir)
        frames.append(df); issues += iss
    clean = pd.concat(frames, ignore_index=True).sort_values("order_date")
    clean["order_date"] = clean["order_date"].dt.normalize()
    clean["month"] = clean["order_date"].dt.to_period("M").astype(str)
    clean["revenue"] = clean["qty"] * clean["unit_price"]
    done = clean[clean.status == "Completed"]
    issues_df = pd.DataFrame(issues, columns=["channel", "file", "row", "order_id",
                                              "category", "reason"])

    kpis = {
        "Net revenue (completed orders, PKR)": done.revenue.sum(),
        "Completed orders": done.order_id.nunique(),
        "Units sold": int(done.qty.sum()),
        "Average order value (PKR)": round(done.revenue.sum() / done.order_id.nunique()),
        "Cancelled orders": int((clean.status == "Cancelled").sum()),
        "Returned orders": int((clean.status == "Returned").sum()),
        "Cancel + return rate": round((clean.status != "Completed").mean(), 4),
        "Rows with problems (see Data Issues)": len(issues_df),
    }
    by_channel = (clean.pivot_table(index="channel", columns="status", values="order_id",
                                    aggfunc="count", fill_value=0)
                  .join(done.groupby("channel").revenue.sum().rename("Revenue (PKR)"))
                  .reset_index().rename(columns={"channel": "Channel"}))
    by_channel["Share of revenue"] = by_channel["Revenue (PKR)"] / by_channel["Revenue (PKR)"].sum()
    monthly = (done.pivot_table(index="month", columns="channel", values="revenue",
                                aggfunc="sum", fill_value=0))
    monthly["Total"] = monthly.sum(axis=1)
    monthly = monthly.reset_index().rename(columns={"month": "Month"})
    products = (done.groupby("product").agg(Units=("qty", "sum"), Revenue=("revenue", "sum"),
                                             Orders=("order_id", "nunique"))
                .sort_values("Revenue", ascending=False).reset_index()
                .rename(columns={"product": "Product"}))
    returns = (clean.assign(bad=clean.status != "Completed").groupby("product").bad.mean()
               .rename("Cancel/return rate"))
    products = products.join(returns, on="Product")
    cities = (done.groupby("city").agg(Orders=("order_id", "nunique"), Revenue=("revenue", "sum"))
              .sort_values("Revenue", ascending=False).reset_index().rename(columns={"city": "City"}))
    issue_summary = (issues_df.groupby(["file", "category"]).size().rename("rows")
                     .reset_index())

    write_excel(out, kpis, by_channel, monthly, products, cities, clean, issues_df)
    return {"clean_rows": len(clean), "issues": issues_df, "issue_summary": issue_summary,
            "kpis": kpis}


def write_excel(out, kpis, by_channel, monthly, products, cities, clean, issues_df):
    with pd.ExcelWriter(out, engine="xlsxwriter", datetime_format="yyyy-mm-dd") as xw:
        wb = xw.book
        F = {
            "title": wb.add_format({"bold": True, "font_size": 16, "font_color": "#1F4E78"}),
            "sub": wb.add_format({"italic": True, "font_color": "#666666"}),
            "head": wb.add_format({"bold": True, "font_color": "white", "bg_color": "#1F4E78",
                                   "border": 1, "text_wrap": True, "valign": "vcenter"}),
            "label": wb.add_format({"bold": True, "bg_color": "#DDEBF7", "border": 1}),
            "pkr": wb.add_format({"num_format": "#,##0", "border": 1}),
            "int": wb.add_format({"num_format": "#,##0"}),
            "money": wb.add_format({"num_format": "#,##0"}),
            "pct": wb.add_format({"num_format": "0.0%"}),
            "pctb": wb.add_format({"num_format": "0.0%", "border": 1}),
        }

        def table(df, sheet, row=0, col=0, fmts=None, widths=None):
            df.to_excel(xw, sheet_name=sheet, startrow=row, startcol=col, index=False)
            ws = xw.sheets[sheet]
            for i, c in enumerate(df.columns):
                ws.write(row, col + i, c, F["head"])
                fmt = (fmts or {}).get(c)
                ws.set_column(col + i, col + i, (widths or {}).get(c, max(12, len(str(c)) + 2)),
                              F[fmt] if fmt else None)
            return ws

        # ---- Summary
        ws = wb.add_worksheet("Summary"); xw.sheets["Summary"] = ws
        ws.write("A1", "Multi-Store Sales Report", F["title"])
        months = monthly["Month"]
        ws.write("A2", f"Shopify + Daraz + WooCommerce · {months.iloc[0]} to {months.iloc[-1]}",
                 F["sub"])
        ws.set_column("A:A", 38); ws.set_column("B:B", 16)
        for i, (k, v) in enumerate(kpis.items()):
            ws.write(3 + i, 0, k, F["label"])
            ws.write(3 + i, 1, v, F["pctb"] if "rate" in k else F["pkr"])
        r0 = 4 + len(kpis) + 1
        table(by_channel, "Summary", row=r0, col=0,
              fmts={"Revenue (PKR)": "money", "Share of revenue": "pct"})
        ws.set_column("A:A", 38)

        n = len(by_channel)
        pie = wb.add_chart({"type": "doughnut"})
        rev_col = list(by_channel.columns).index("Revenue (PKR)")
        pie.add_series({"name": "Revenue by channel",
                        "categories": ["Summary", r0 + 1, 0, r0 + n, 0],
                        "values": ["Summary", r0 + 1, rev_col, r0 + n, rev_col],
                        "data_labels": {"percentage": True},
                        "points": [{"fill": {"color": CHANNEL_COLORS[c]}} for c in by_channel["Channel"]]})
        pie.set_title({"name": "Revenue by channel"})
        pie.set_legend({"position": "bottom"})
        ws.insert_chart("H2", pie, {"x_scale": 1.0, "y_scale": 1.0})

        # ---- Monthly
        table(monthly, "Monthly", fmts={c: "money" for c in monthly.columns if c != "Month"})
        line = wb.add_chart({"type": "column", "subtype": "stacked"})
        for i, ch in enumerate([c for c in monthly.columns if c not in ("Month", "Total")]):
            ci = list(monthly.columns).index(ch)
            line.add_series({"name": ch, "categories": ["Monthly", 1, 0, len(monthly), 0],
                             "values": ["Monthly", 1, ci, len(monthly), ci],
                             "fill": {"color": CHANNEL_COLORS[ch]}})
        line.set_title({"name": "Monthly revenue by channel (PKR)"})
        line.set_y_axis({"num_format": "#,##0"})
        xw.sheets["Monthly"].insert_chart("G2", line, {"x_scale": 1.3, "y_scale": 1.2})

        # ---- Products
        table(products, "Products", fmts={"Revenue": "money", "Units": "int",
                                         "Cancel/return rate": "pct"},
              widths={"Product": 24})
        bar = wb.add_chart({"type": "bar"})
        bar.add_series({"name": "Revenue", "categories": ["Products", 1, 0, len(products), 0],
                        "values": ["Products", 1, 2, len(products), 2],
                        "fill": {"color": "#2E75B6"}})
        bar.set_title({"name": "Revenue by product (PKR)"})
        bar.set_y_axis({"reverse": True}); bar.set_legend({"none": True})
        bar.set_x_axis({"num_format": "#,##0"})
        xw.sheets["Products"].insert_chart("H2", bar, {"x_scale": 1.2, "y_scale": 1.2})

        # ---- Cities, Clean Data, Data Issues
        table(cities, "Cities", fmts={"Revenue": "money"})
        cd = clean[["channel", "order_id", "order_date", "month", "product", "qty", "unit_price",
                    "revenue", "city", "status", "source_file", "source_row"]]
        ws = table(cd, "Clean Data", fmts={"unit_price": "money", "revenue": "money"},
                   widths={"product": 22, "source_file": 24, "order_date": 12})
        ws.freeze_panes(1, 0); ws.autofilter(0, 0, len(cd), len(cd.columns) - 1)
        ws = table(issues_df, "Data Issues", widths={"reason": 55, "file": 24})
        ws.freeze_panes(1, 0)
        if len(issues_df):
            ws.autofilter(0, 0, len(issues_df), len(issues_df.columns) - 1)
        for sheet in xw.sheets.values():  # print/PDF: landscape, one page wide
            sheet.set_landscape(); sheet.fit_to_pages(1, 0); sheet.hide_gridlines(2)


def main():
    p = argparse.ArgumentParser(description=__doc__,
                                formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("--data", default=str(Path(__file__).parent / "data"))
    p.add_argument("--out", default="Sales_Report.xlsx")
    a = p.parse_args()
    res = build(Path(a.data), Path(a.out))
    k = res["kpis"]
    print(f"Clean rows: {res['clean_rows']}  |  rows flagged: {len(res['issues'])}")
    print(f"Net revenue: PKR {k['Net revenue (completed orders, PKR)']:,.0f}  |  "
          f"completed orders: {k['Completed orders']}")
    print(res["issue_summary"].to_string(index=False))
    print(f"Saved -> {a.out}")


if __name__ == "__main__":
    main()
