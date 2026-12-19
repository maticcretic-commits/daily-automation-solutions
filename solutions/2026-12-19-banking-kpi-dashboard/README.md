# Banking KPI Dashboard — data-model demo

Reference implementation built for a "Banking KPI Data Modeling Specialist" brief
(integrate banking datasets for KPI reporting and Power BI dashboards). All data
is fictional; this is a demo, not client work.

## Problem
Bank KPI reporting usually dies in hand-built extracts: CASA, CD ratio, GNPA and
branch cuts computed differently in every sheet, so no two reports agree.

## Approach
One model, two fact tables, every KPI a live formula:

- `Loans` — 360 fictional loans (12 branches, 6 products) with formula-driven
  DPD bucket and NPA flag (DPD > 90).
- `Deposits` — 600 fictional accounts with a formula-driven CASA/TD flag.
- `Branch_KPIs` — SUMIFS/COUNTIFS rollup per branch: advances, deposits, CASA %,
  CD ratio, GNPA ₹ and %.
- `Product_KPIs` — outstanding share, GNPA % and balance-weighted rate per product.
- `Dashboard` — KPI cards (advances ₹49.78 cr, deposits ₹76.64 cr, CASA 54.51%,
  CD ratio 64.95%, GNPA 6.11%, PAR30 15.71%, 31 NPA accounts, NIM proxy 6.11 pp)
  plus branch charts. The same star-style model feeds Power BI directly.
- `Checks` — 7 reconciliation checks (branch/product rollups vs fact totals);
  all PASS after a LibreOffice recalculation, matching the Python ground truth
  in `data/ground_truth.json` exactly.

Definitions: CASA = Savings + Current; CD ratio = Advances / Deposits;
GNPA = DPD > 90; PAR30 = DPD > 30; NIM proxy = balance-weighted loan rate
minus balance-weighted deposit rate (demo simplification, not regulatory NIM).

## Run it
```bash
python3 make_data.py     # regenerate the fictional dataset (seeded)
python3 generate.py      # rebuild banking-kpi-dashboard.xlsx
python3 tests/test_generate.py
```
Paste fresh loan/deposit extracts over the data rows and every KPI, rollup and
check refreshes — no hard-coded totals anywhere.
