# Annual GSTR-1 Sales Reconciliation

Reference implementation built for a Freelancer.com brief: *"Annual GSTR-1 Sales
Reconciliation"* — full financial-year reconciliation of books against GSTR-1 in
an existing format, covering sales invoices, customer advances and credit/debit
notes. This is a demo on fully fictional data, not client work.

## What it does

`gstr1-reconciliation.xlsx` reconciles a full year of books sales against
GSTR-1 outward supplies, invoice by invoice:

- **Guide** — purpose, definitions, how to refresh.
- **Books_Sales / GSTR1_Outward** — the two fact tables (240 / 237 fictional
  FY2025-26 invoices). Month is a live formula.
- **Recon** — union of all 245 invoice numbers. Books and GSTR-1 taxable/tax
  are `SUMIF` lookups; difference and status are formulas:
  `MATCHED` (226) · `AMOUNT MISMATCH` (6) · `MISSING IN GSTR-1` (8) ·
  `ONLY IN GSTR-1` (5).
- **Notes_Advances** — 12 credit notes (2 not reported in GSTR-1), 4 debit
  notes, and 18 customer advances with received / adjusted / open tracking
  (₹8,77,000 open).
- **Summary** — status rollup plus month-wise books-vs-GSTR-1 taxable and tax
  (`COUNTIF`/`SUMIF`), so the month a difference entered is visible.
- **Dashboard** — formula KPI cards (books taxable ₹4,89,00,300 vs GSTR-1
  ₹4,82,63,100; 92.2% match rate) and two native charts.
- **Checks** — 7 integrity checks reconciling Recon and Summary back to both
  fact tables; all must read PASS.

Every derived figure is a live Excel formula — paste fresh books / GSTR-1
extracts over the data rows, extend the Recon invoice list, and the whole
reconciliation refreshes. No macros, no VBA.

## Run it

```bash
python3 make_data.py    # regenerate the fictional CSVs (seed 20261221)
python3 generate.py     # build gstr1-reconciliation.xlsx
python3 tests/test_generate.py   # LibreOffice headless recalc vs ground truth
```

Tests recalculate the workbook in LibreOffice and assert every KPI, status
count and check against independently computed ground truth, with zero
formula errors.

## Files

- `make_data.py` — seeded fictional data generator with known injected
  exceptions (missing / mismatched / GSTR-1-only invoices, unreported credit
  notes, open advances).
- `generate.py` — workbook builder (openpyxl, formulas only for derived cells).
- `data/` — generated CSVs + `ground_truth.json`.
- `tests/test_generate.py` — recalc verification.
- `gstr1-reconciliation.xlsx` — the built workbook.
