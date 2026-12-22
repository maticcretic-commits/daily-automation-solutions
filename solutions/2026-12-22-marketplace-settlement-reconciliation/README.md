# Online Sales Settlement Reconciliation

Reference implementation built for a Freelancer.com brief: *"Online Sales Data
Reconciliation Specialist"* — reconcile online sales orders and payments and
report discrepancies. This is a demo on fully fictional data, not client work.

## What it does

`marketplace-settlement-reconciliation.xlsx` reconciles what a seller should
have received against what marketplaces actually paid, order by order:

- **Guide** — purpose, status definitions, how to refresh.
- **Orders** — 320 fictional Oct–Dec 2026 orders across Amazon, Flipkart,
  Meesho and an own website. Expected Commission and Expected Net
  (gross − commission % − fixed fee) are live formulas.
- **Settlements** — 313 settlement lines with amount received and any
  refund/return deductions recorded separately.
- **Recon** — union of all 325 order IDs; Expected / Received / Deductions are
  `SUMIF` lookups, Difference, Unexplained and Status are formulas:
  `MATCHED` (286) · `SHORT - EXPLAINED` (10, shortfall = refunds) ·
  `SHORT - UNEXPLAINED` (8, ₹3,670 to claim) · `MISSING SETTLEMENT`
  (12, ₹39,779 never paid) · `OVERPAID` (4) · `ONLY IN SETTLEMENT` (5).
- **Channel_Summary** — status rollup plus channel-wise gross / expected /
  received / unexplained (`COUNTIF`/`SUMIF`/`SUMIFS`), so the channel leaking
  money is visible at a glance.
- **Dashboard** — formula KPI cards (gross ₹17,07,045; expected net
  ₹15,38,383; received ₹14,99,664; 89.4% match rate) and two native charts.
- **Checks** — 7 integrity checks reconciling Recon and Channel_Summary back
  to both fact tables; all must read PASS.

The key design choice: deductions are a separate column, so a short payment
caused by a genuine refund never masquerades as a marketplace error — only
the unexplained remainder becomes a claim list. Every derived figure is a
live Excel formula; paste fresh order/settlement extracts over the data rows,
extend the Recon order list, and the whole reconciliation refreshes.
No macros, no VBA.

## Run it

```bash
python3 make_data.py    # regenerate the fictional CSVs (seed 20261222)
python3 generate.py     # build marketplace-settlement-reconciliation.xlsx
python3 tests/test_generate.py   # LibreOffice headless recalc vs ground truth
```

Tests recalculate the workbook in LibreOffice and assert every KPI, status
count and check against independently computed ground truth, with zero
formula errors.

## Files

- `make_data.py` — seeded fictional data generator with known injected
  exceptions (missing / explained-short / unexplained-short / overpaid /
  settlement-only lines).
- `generate.py` — workbook builder (openpyxl, formulas only for derived cells).
- `data/` — generated CSVs + `ground_truth.json`.
- `tests/test_generate.py` — recalc verification.
- `marketplace-settlement-reconciliation.xlsx` — the built workbook.
