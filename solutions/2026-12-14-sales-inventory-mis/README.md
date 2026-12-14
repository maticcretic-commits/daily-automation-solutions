# Sales & Inventory MIS Dashboard

Reference implementation (demo, fictional data) for a common client brief: MIS reports from accounting/billing data covering sales by customer/product/period, inventory low-stock, and outstanding/overdue receivables.

## What it builds
`generate.py` reads `data/sales.csv`, `data/inventory.csv`, `data/receivables.csv` and produces `sales-inventory-mis.xlsx` — a genuine multi-sheet workbook where every summary figure is a live Excel formula (no macros, no hard-coded totals):

- **Dashboard** — 8 KPIs (total sales, qty, stock value, low-stock count, outstanding, overdue outstanding/invoices, best month), receivables aging table, 3 native charts. As-of date cell drives aging.
- **Raw_Sales** — line amount + month derived by formula, AutoFilter, frozen panes.
- **Inventory** — stock value + LOW STOCK / OK status by formula, conditional formatting.
- **Receivables** — outstanding, days overdue vs as-of date, aging bucket (Current / 1-30 / 31-60 / 60+) by formula.
- **Monthly / Customer** — SUMIF rollups; customer share % and outstanding.
- **Checks** — 5 integrity checks (monthly/customer totals reconcile to raw, aging + paid = invoiced, no negative outstanding, stock value positive). All must read PASS.
- **Guide** — handover notes: paste new rows, summaries refresh.

## Run
```bash
python3 make_data.py   # regenerate fictional demo data (seeded)
python3 generate.py    # build sales-inventory-mis.xlsx
python3 -m pytest tests/ -q   # formula + LibreOffice recalc verification
```
Requires `openpyxl`. Tests recalculate the workbook headlessly in LibreOffice and compare KPIs against independent Python ground truth.
