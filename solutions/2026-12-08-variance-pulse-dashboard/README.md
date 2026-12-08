# VariancePulse — Excel Data Analytics & Accounting Support Factory

A working demo built around a real Freelancer brief: **"Excel Data Analytics
and Accounting Support"** (Freelancer project ID 40854316) — summary
reports/charts, trend and variance analysis, with later scope covering ledger
reconciliation, ageing reports and internal-controls testing.

The demo uses a fictional company (**Sharma Traders, Patna** — FMCG
wholesaler, Apr–Sep 2026) and deterministic seeded data, so anyone can
re-run it and get identical inputs and the same workbook.

## What it builds

`python3 generate.py` writes `data/*.csv` (the inputs) and
`variance-pulse.xlsx` — a genuine multi-sheet Excel workbook (OOXML via
openpyxl, no pandas, no macros):

| Sheet | Contents |
|---|---|
| Raw_Ledger | ~240 dated ledger rows; Month is a live `TEXT()` formula; AutoFilter + frozen panes |
| Budget | Monthly budget by category |
| Summary | Monthly income / expense / net, all live `SUMIFS` off the ledger; budget columns, variance and variance %; TOTAL row |
| Variance | Budget vs actual by category with variance and variance %; red/green conditional formatting |
| Ageing | 40 receivables with formula ageing buckets (Current / 1–30 / 31–60 / 61–90 / 90+ / Settled) off an editable as-of date cell (2026-09-30); bucket summary via `SUMIFS` |
| Checks | 6 reconciliation / integrity checks — ledger totals vs Summary, ageing total vs bucket total, budget tie-out, blank-category count. All must read `OK` |
| Dashboard | 5 formula-wired KPIs (total income, total expense, net, net vs budget, overdue 90+) + 3 native Excel charts (monthly net column, actual-vs-budget line, ageing pie) |

Every figure in the workbook is a live formula — nothing is pasted as a
value. Change the as-of date or a budget figure and the dashboard moves.

## Run it

```bash
python3 generate.py            # rebuild data/*.csv + variance-pulse.xlsx
python3 -m unittest test_generate -v   # 12 tests, incl. LibreOffice recalc
```

The recalc tests use LibreOffice headless (`soffice --convert-to xlsx`) to
recompute the workbook and compare every formula-driven figure against an
independent Python ground truth computed from the CSVs.

## How it maps to the brief

- **Summary reports/charts** → Summary + Dashboard sheets, 3 native charts.
- **Trend and variance analysis** → month-by-month net with variance vs
  budget, plus per-category variance.
- **Ledger reconciliation** → Checks sheet (ledger totals tie to Summary).
- **Ageing reports** → Ageing sheet with buckets and an overdue 90+ KPI.
- **Internal-controls testing** → Checks sheet (blank-category count,
  totals tie-out; a non-zero difference flags `FAIL` in red).

## Reference

- Freelancer brief: https://www.freelancer.com/projects/data-analysis/Excel-Data-Analytics-Accounting-Support/details
- Demo only — not client work. No real client data is used anywhere.
