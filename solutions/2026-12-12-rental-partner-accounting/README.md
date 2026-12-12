# RentPartnerForge — Rental Property & Partner Accounting

A formula-driven rental-management workbook: rent roll, collections, arrears,
occupancy, monthly P&L and partner cash balances — in one file that updates
itself when you paste new receipts. No macros, no add-ins.

Built as a reference implementation for a recurring client brief: *"a complete
rental property management & partner accounting system — occupancy, rent
collected, outstanding rent, expenses, net profit and partner cash balances,
auto-updating, not a website."* Sample data is fictional and seeded
(3 properties, 24 units, Apr–Sep 2026, AED).

## What you get — `rental-partner-accounting.xlsx` (12 sheets)

| Sheet | What it does |
|---|---|
| Guide | How to use and extend the workbook |
| Raw_Units | One row per unit: property, tenant, monthly rent, status |
| Raw_RentDue | One row per unit-month; Collected / Outstanding / Status are **live formulas** |
| Raw_Collections | Paste each rent receipt here (unit, month it pays for, date, amount) |
| Raw_Expenses | Expenses by month / property / category |
| Raw_PartnerTxns | Partner capital in, drawings out |
| Monthly_PnL | Rent due vs collected, collection %, expenses, net — per month |
| Occupancy | Units, occupancy %, contracted vs potential rent, vacancy loss |
| Arrears | Per-unit outstanding and months in arrears |
| Partner_Balances | Capital + share of net profit − drawings = cash balance, per partner |
| Checks | 10 integrity checks that must all read PASS |
| Dashboard | KPIs, focus-month picker (dropdown), 3 native charts |

Every summary cell is a live `SUMIFS` / `COUNTIFS` / `INDEX-MATCH` formula over
the `Raw_*` sheets. Add a collection row and the arrears list, P&L, partner
balances and dashboard move with it — nothing to re-run.

**Google Sheets:** File → Import the `.xlsx`; all formulas carry over. A linked
Google Form can append receipts straight into `Raw_Collections`, which is how
the "Forms + auto-updating dashboard" version of this brief is delivered.

## Sample numbers (seeded demo)

- 24 units, 21 occupied (87.5%), 3 vacant
- Rent due AED 612,000 over 6 months; collected AED 551,400 (**90.1%**)
- Outstanding / arrears AED 60,600 across 12 units
- Expenses AED 62,731; net profit AED 488,669
- Partner balances split 50 / 30 / 20 after capital and drawings
- All 10 integrity checks PASS; zero formula errors

## Run it

```bash
python3 make_data.py   # regenerate the seeded sample CSVs + ground truth
python3 generate.py    # rebuild rental-partner-accounting.xlsx
python3 -m pytest tests/ -q   # recalc in LibreOffice, verify vs ground truth
```

Requires Python 3.10+ and `openpyxl`; tests also use LibreOffice headless to
recalculate the workbook and compare every headline figure against independent
Python ground truth.

## Adapting to a real portfolio

Replace the CSVs in `data/` with your units, rent schedule, receipts, expenses
and partner transactions (same columns), extend `MONTHS` / `PROPERTIES` /
`PARTNERS` in `generate.py`, and re-run. Or skip Python entirely: edit the
`Raw_*` sheets in place — the formulas do the rest.
