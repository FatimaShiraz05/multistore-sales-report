"""Self-check: every injected problem is caught, nothing else is, and totals add up."""
import json
from pathlib import Path

import pandas as pd

from report import build

DATA = Path(__file__).parent / "data"
res = build(DATA, Path("_check.xlsx"))
Path("_check.xlsx").unlink()
issues, expected = res["issues"], json.loads((DATA / "injected_issues.json").read_text())

ok = True
for file, cats in expected.items():
    for cat, n in cats.items():
        got = int(((issues.file == file) & (issues.category == cat)).sum())
        if got != n:
            ok = False; print(f"MISMATCH {file} {cat}: expected {n}, got {got}")
assert set(issues.category) <= {c for f in expected.values() for c in f}, "unexpected category"

# every flagged row number points at the right line in the source file
def raw(file):
    p = DATA / file
    return pd.read_excel(p, dtype=str) if p.suffix == ".xlsx" else pd.read_csv(p, dtype=str)
for file in expected:
    df = raw(file)
    for r in issues[issues.file == file].itertuples():
        line = df.iloc[r.row - 2]
        if r.category == "blank":
            assert line.isna().all(), (file, r.row)
        else:
            first = str(line.iloc[0]).lstrip("#")
            assert first == str(r.order_id).lstrip("#"), (file, r.row, first, r.order_id)

total_rows = sum(len(raw(f)) for f in expected)
assert res["clean_rows"] + len(issues) == total_rows, "rows lost!"

# independent revenue check straight from the clean sheet
cd = pd.read_excel("Sales_Report_Sample.xlsx", sheet_name="Clean Data")
rev = (cd[cd.status == "Completed"].qty * cd[cd.status == "Completed"].unit_price).sum()
assert rev == res["kpis"]["Net revenue (completed orders, PKR)"]
print("cities:", sorted(cd.city.unique()))
print("products:", cd["product"].nunique(), "| channels:", sorted(cd.channel.unique()))
print("ALL CHECKS PASSED" if ok else "CHECKS FAILED",
      f"- {len(issues)} issues, {res['clean_rows']} clean rows, {total_rows} source rows")
