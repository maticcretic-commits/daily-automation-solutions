# Financial Data Cleaning & Reporting Pack

A working demo for financial-data-cleaning and reporting-dashboard briefs:
a messy finance export in, a cleaned ledger and a decision-ready
reporting pack out — with every removed row accounted for, never
silently dropped.

## The problem

Finance exports arrive dirty: four date formats in one column, the same
category spelled five ways ("salary", "STAFF COST", "Staff"), amounts
with ₹ symbols, commas and "Rs." prefixes, exact duplicate rows,
reversals, blank amounts and impossible dates. Cleaning by hand in a
spreadsheet is slow, and worse, unauditable — nobody can say what was
removed or why the totals moved.

## What this builds

`generate.py` creates a fictional messy export (273 rows, Jul–Dec 2026,
5 branches, 9 income/expense categories) and runs a repeatable cleaning
pipeline: parse mixed date formats, strip currency symbols/commas,
map category aliases to one canonical chart of accounts, remove exact
duplicates, keep reversals as negative rows, and log every reject with
its reason. Result: 249 clean rows, 24 rejects (14 exact duplicates).

`financial-reporting-pack.xlsx` then reports on the cleaned data —
every figure is a live formula, so next month's cleaned rows update
the whole pack:

- **Dashboard** — total income ₹35,34,151, total expense ₹28,67,550,
  net surplus ₹6,66,601, expense-to-income ratio, row counts, plus
  monthly income-vs-expense and category charts.
- **Clean_Data** — the only input sheet; a formula Month column feeds
  the monthly roll-up, with headroom for 300 more rows.
- **Monthly_PL** — income, expense, net and expense ratio per month
  via `SUMIFS`, with a tied-out total row.
- **By_Category** — amount, share of its type, and transaction count
  per category via `SUMIF`/`COUNTIF`.
- **Rejects_Log** — every duplicate, bad date, blank amount and
  unknown category, with the reason. Nothing disappears silently.
- **Checks** — 7 integrity checks (monthly and category totals tie to
  the dashboard; clean + rejects = rows received). Must read 7/7 PASS.

## Run it

```bash
python3 generate.py            # writes data/ + financial-reporting-pack.xlsx
python3 tests/test_generate.py # cleaning rules + LibreOffice recalc vs ground truth
```

Requires `openpyxl`. Sample data is fictional; amounts are in INR.
`data/ground_truth.json` holds the independently computed Python totals
the workbook formulas must reproduce (verified by LibreOffice headless
recalc in the test suite).
