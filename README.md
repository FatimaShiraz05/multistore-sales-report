# Multi-Store Sales Report Automation

**🔴 Live demo: [multistore-sales-report.streamlit.app](https://multistore-sales-report.streamlit.app)**

An online seller sells on **Shopify, Daraz and WooCommerce**, and every month they get three exports that look nothing alike. This Python script combines them into **one clean Excel report** with KPIs and charts. It also lists every row it could not trust, so no data disappears silently.

![Summary sheet](screenshots/summary.png)

## The problem: every channel exports differently

| | Shopify (CSV) | Daraz (Excel) | WooCommerce (CSV) |
|---|---|---|---|
| Order date | `2026-07-04 16:15:00 +0500` | `04 Jul 2026` | `04/07/2026` |
| Price | `7500` | `Rs. 7,500` | `PKR 7500.00` |
| Status | paid / voided / refunded | Delivered / Canceled / Returned | completed / cancelled / refunded |
| Column names | `Lineitem name`, `Shipping City` | `Item Name`, `City` | `product`, `billing_city` |

On top of that, the data is messy in the same ways real exports are:

- **Product names:** `MECHANICAL KEYBOARD`, `Mechanical-Keyboard`, `  Mechanical Keyboard `
- **City names:** `LHR`, `lahore`, `Pindi`, `KHI`
- **Bad rows:** duplicates, blank rows, missing or negative quantities, `"two"` as a quantity, impossible dates like `31/02/2026`, `Rs. -` as a price, and products that are not in the catalogue

## What the script does

1. **Maps each channel to one standard schema.** The per-channel settings live in one `CHANNELS` dictionary, so adding a new channel (Amazon, a POS export, etc.) takes about 10 lines.
2. **Reads dates with each channel's own format.** `04/07/2026` is read as 4 July, never 7 April.
3. **Cleans values:** parses money text into numbers, matches product names to the catalogue, standardises city names and maps every status to Completed, Cancelled or Returned.
4. **Validates every row.** Rows it cannot trust go to a **Data Issues** sheet with the file name, the exact row number (as Excel shows it), the order ID and the reason.
5. **Builds the report** with XlsxWriter, including native Excel charts.

## Output: `Sales_Report_Sample.xlsx`

| Sheet | Contents |
|---|---|
| **Summary** | KPIs (net revenue, orders, units, average order value, cancel + return rate), a per-channel table and a revenue-share doughnut chart |
| **Monthly** | Revenue by month and channel, with a stacked column chart |
| **Products** | Units, revenue, orders and cancel/return rate per product, with a chart |
| **Cities** | Orders and revenue by city |
| **Clean Data** | All 1,089 valid rows in the standard schema, each linked back to its source file and row |
| **Data Issues** | All 23 rejected rows with their reasons |

| Monthly | Products |
|---|---|
| ![Monthly](screenshots/monthly.png) | ![Products](screenshots/products.png) |

Example rows from **Data Issues**:

| Channel | File | Row | Order | Reason |
|---|---|---|---|---|
| Shopify | shopify_orders.csv | 12 | #1011 | Missing quantity |
| Shopify | shopify_orders.csv | 57 | #1056 | Invalid or missing date: 'not available' |
| Shopify | shopify_orders.csv | 423 | #1004 | Exact duplicate of row 5 |
| Daraz | daraz_orders.xlsx | 22 | DZ-50021 | Invalid or missing price: 'Rs. -' |
| Daraz | daraz_orders.xlsx | 143 | DZ-50141 | Product not in catalogue: 'Gaming Chair' |

## Verified, not just "looks right"

`check_report.py` checks the output against the list of problems deliberately injected by `generate_sample_data.py`:

- Each type of problem in each file is caught exactly as many times as it was injected (23 in total), and nothing else is flagged.
- Every reported row number points to the correct line in the source file.
- Clean rows plus flagged rows equal the source rows (1,089 + 23 = 1,112), so nothing is lost.
- Revenue recalculated independently from the Clean Data sheet matches the KPI.

```
ALL CHECKS PASSED - 23 issues, 1089 clean rows, 1112 source rows
```

## How to run

```bash
python -m venv .venv
.venv\Scripts\activate            # Windows  (macOS/Linux: source .venv/bin/activate)
pip install -r requirements.txt

python generate_sample_data.py    # (re)create the messy sample files in data/
python report.py --out Sales_Report.xlsx
python check_report.py            # optional self-check
streamlit run app.py              # dashboard at http://localhost:8501
```

To use it with real data, put your own exports in a folder and run `python report.py --data path\to\folder`. If a column name differs, change it in `CHANNELS`, and the script will tell you exactly which expected column it could not find.

**Tech:** Python, pandas, XlsxWriter (native Excel charts), openpyxl.
