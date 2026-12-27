# Budget vs Actual — Monthly Financial Reporting Pack

A working demo for ongoing Excel financial-reporting briefs: raw monthly
financial lines in, a decision-ready reporting pack out — every figure a
live formula, nothing hard-typed downstream.

## The problem

Monthly reporting usually dies in copy-paste: budget in one file, actuals in
another, variance worked out by hand, and a dashboard nobody trusts because
it never ties back to the raw lines.

## What this builds

`generate.py` creates fictional Jan–Dec 2026 data (10 lines × 12 months =
120 rows: revenue, COGS, opex, each with budget and actual) and builds
`budget-vs-actual-reporting.xlsx`:

- **Guide** — how to paste new months and read the pack.
- **Raw_Data** — the only input sheet. Variance (INR and %) is a pre-filled
  formula with headroom, so appended months calculate themselves.
- **Monthly_PL** — budget vs actual revenue, COGS, gross profit, opex,
  EBITDA (actual and budget) and EBITDA margin, all `SUMIFS` from Raw_Data.
- **By_Category** — annual budget/actual/variance per line with a
  Favourable/Adverse signal that knows revenue and cost move opposite ways.
- **Dashboard** — 8 KPI cells (revenue, revenue vs budget, gross margin,
  EBITDA, EBITDA vs budget, EBITDA margin, opex, best revenue month) plus
  two native charts: monthly revenue budget vs actual, monthly EBITDA
  actual vs budget.
- **Checks** — 7 integrity checks (row count, raw-to-report tie-outs,
  gross/EBITDA arithmetic, blank-type guard). Must read 7/7 PASS.

## Run it

```bash
python3 generate.py            # writes data/ + budget-vs-actual-reporting.xlsx
python3 -m pytest tests/ -q    # or run the test functions directly
```

Requires `openpyxl`. Sample data is fictional; figures are in INR.
`data/ground_truth.json` holds the independently computed Python totals the
workbook formulas must reproduce (verified by LibreOffice headless recalc).
