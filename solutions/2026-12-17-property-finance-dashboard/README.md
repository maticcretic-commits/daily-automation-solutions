# Property Finance Dashboard — rent roll, arrears ageing, lease expiry

Reference implementation built around a real freelance brief:
*"Manage Office Property Finances"* — remote financial operations for office
buildings (rent roll, lease expiry, security deposits, CAM charges, tenant
ledgers, arrears and monthly reconciliation). This demo runs on a fictional
portfolio of 3 buildings / 54 units with 6 months of tenant invoices, so the
method is auditable end to end; swapping in a real rent roll and invoice
ledger needs no structural change.

## Problem

A property manager's month-end questions are always the same: what is the
rent roll, who owes what and for how long, how much deposit cover is held,
and which leases expire soon enough to put rent at risk? Answering from raw
ledgers by hand is slow and error-prone; the answers should fall out of the
data automatically.

## Approach

1. **Rent roll** (`data/rent_roll.csv`): one row per unit — area, rent and
   CAM per sqm, deposit held, lease dates. Monthly rent/CAM, days to expiry
   and expiry bucket are **live formulas**, not pasted values.
2. **Tenant ledger** (`data/invoices.csv`): one row per invoice (Jul–Dec
   2026). Outstanding, days overdue and ageing bucket (0–30 / 31–60 /
   61–90 / 90+) are live formulas driven by the as-of date on the Guide
   sheet — record a payment and arrears re-age instantly.
3. **Arrears sheet**: ageing buckets, collection rate by property, and a
   tenant chase list (every tenant's balance via SUMIF, worst first).
4. **Dashboard**: occupancy, monthly rent roll + CAM recovery, deposits
   held, collection rate, arrears expressed as months of billing, and rent
   at risk from leases expiring within 90 days — with charts.
5. **Checks**: 7 integrity checks (ageing reconciles, expiry covers every
   unit, chase list sums to outstanding, …) that must all read PASS.

## Workbook (`property-finance-dashboard.xlsx`)

Guide · Rent_Roll · Ledger · Arrears · Dashboard · Checks.
No macros, no external links; paste in a new month's invoices, copy the
formulas down, move the as-of date, and the month-end pack is done.

## Run it

```bash
python3 make_data.py     # regenerate the fictional portfolio (seeded)
python3 generate.py      # build the workbook
python3 -m pytest tests/ # LibreOffice recalc vs Python ground truth
```

Requires `openpyxl`; tests additionally use LibreOffice headless.
