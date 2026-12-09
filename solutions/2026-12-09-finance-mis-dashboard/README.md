# FinanceMISForge — Automated Finance MIS Dashboard

A working demo built around a real freelance brief: **"Automated Finance
MIS Dashboard"** — Excel MIS dashboards that auto-generate from daily
data dumps (monthly P&L, branch-wise profitability, expenses, ageing,
cash flow) with live dashboards, charts, KPIs and automated refresh.

> Demo / reference implementation, not client work. The company
> (Khandelwal Trading Co., Patna) and every figure in it are fictional,
> seeded and deterministic.

## What it does

Daily sales, expense and collection dumps go into three Raw sheets.
Everything else is live formulas — nothing is hard-coded:

- **Monthly_PnL** — month-wise P&L (Sales, COGS, Gross Profit, Expenses,
  Collections, Net Profit, GP/Net margin) via SUMIFS on the raw dumps.
- **Branch** — branch-wise profitability + collection efficiency.
- **Ageing** — outstanding by ageing bucket (Current / 1–30 / 31–60 /
  61–90 / 90+ / Settled) off one editable as-of date (`Ageing!B2`).
- **Cashflow** — monthly cash in (collections) vs cash out (expenses),
  net cash and a running cumulative.
- **Checks** — 10 integrity checks against independent Python totals.
- **Dashboard** — focus-month dropdown driving 6 KPIs, a monthly trend
  table, and 3 native charts (monthly sales vs net profit, net profit by
  branch, outstanding by ageing bucket).

## Refreshing it (the automated part)

1. Paste each day's new dump rows at the bottom of `Raw_Sales`,
   `Raw_Expenses` and `Raw_Collections` (above the TOTAL row).
2. Copy the formula columns down (Collected, Outstanding, Month, Days
   Overdue, Ageing Bucket on Raw_Sales; Month on the other two). The
   SUMIFS ranges already run to row 2000, so pasted rows are picked up.
3. `Monthly_PnL`, `Branch`, `Ageing`, `Cashflow` and the Dashboard update
   themselves. Change the as-of date on `Ageing!B2` to re-age every
   outstanding invoice at once.

## Files

- `finance-mis-dashboard.xlsx` — the workbook (10 sheets).
- `generate.py` — builds the workbook from the CSVs (openpyxl).
- `make_data.py` — generates the seeded fictional dumps + ground truth.
- `data/daily_sales.csv` — daily sales dump (invoices, Apr–Sep 2026).
- `data/daily_expenses.csv` — daily expense dump.
- `data/daily_collections.csv` — daily receipts dump.
- `data/ground_truth.json` — independent Python totals used by the tests.
- `tests/test_generate.py` — test suite (see below).

## How to run

```bash
python3 make_data.py      # regenerate the seeded dumps + ground truth
python3 generate.py       # rebuild finance-mis-dashboard.xlsx
python3 -m unittest discover -s tests -v
```

## Tests

26 tests, all passing, including a LibreOffice headless recalculation of
the generated workbook against the independent Python ground truth:

- data sanity (row counts, positive totals, collection efficiency in
  band, every branch profitable, ageing buckets sum to outstanding,
  cash-flow cumulative ties to collections minus expenses);
- formula hygiene (no short range literals, no structured references,
  SUMIFS wiring, focus-month dropdown, 3 charts, 10 sheets);
- recalculation (zero formula errors; Raw totals, monthly P&L, branch,
  ageing, cash flow and Dashboard KPIs all match ground truth; all 10
  integrity checks PASS).

Verified figures (Apr–Sep 2026): total sales, net profit, outstanding
and overdue-90+ are computed live in the workbook and asserted in the
tests — see `data/ground_truth.json` for the exact numbers.
