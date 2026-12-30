# Inventory MIS Pack — Excel Data Cleaning + Stock-and-Movement Reporting

Reference implementation built around a representative client brief: *clean
operations / inventory / staff Excel data and build inventory
stock-and-movement MIS reporting*. All data is fictional.

## The problem

A distributor's movement export arrives dirty — mixed date formats,
inconsistent SKU casing, warehouse aliases ("MUZ HUB", "patna"), exact
duplicate rows, blank quantities, unknown SKUs and movement types. Reporting
straight off that file overstates stock and hides what needs reordering.

## The approach

1. **Clean with an audit trail** (`generate.py`): normalise dates, SKUs,
   warehouses and movement types; drop exact duplicates; log every rejected
   row with its reason (`Rejects_Log`) — nothing is silently discarded.
   Result here: 812 messy rows → 776 clean movements + 36 rejects
   (18 duplicates removed).
2. **Live-formula MIS** (`inventory-mis.xlsx`): every figure is an Excel
   formula over the cleaned ledger, not a pasted value. Paste new cleaned
   rows into `Movements` (headroom to row 2500) and the whole pack refreshes.

## Workbook

| Sheet | What it shows |
|---|---|
| `Guide` | How to use, definitions |
| `Dashboard` | 11 KPI cards + stock-value charts by warehouse and category |
| `Stock_MIS` | 120 SKU × warehouse lines: opening, receipts, returns, adjustments, issues (all `SUMIFS`), closing, stock value, status, days cover, suggested order |
| `Movements` | Cleaned movement ledger (776 rows, 1 Oct – 31 Dec 2026) |
| `By_Warehouse` / `By_Category` | `SUMIF`/`COUNTIFS` splits that tie to the total |
| `Reorder_Queue` | 29 below-reorder / out-of-stock lines, urgency-sorted, formula-linked |
| `Rejects_Log` | 36 dirty rows with reasons |
| `Checks` | 7 tie-out checks, all must read `PASS` |

Status rules: Out of stock (closing 0) · Below reorder (closing ≤ reorder
level) · Dead stock (no issues all quarter) · Overstocked (closing > 4×
reorder level) · Healthy. Days cover = closing ÷ (issues ÷ 92 days).
Suggested order = 2 × reorder level − closing, floored at 0.

## Headline numbers (fictional demo)

- Closing stock: 18,430 units worth ₹3,11,98,166 across 3 warehouses
- 29 of 120 lines below reorder / out of stock → reorder queue
- 11 dead-stock lines locking up ₹14,70,564
- Quarter movement: 15,769 units received, 10,291 issued

## How to run

```bash
python3 generate.py            # rebuilds data/ + inventory-mis.xlsx, prints ground truth
python3 tests/test_generate.py # verifies cleaning, stock identity and workbook formulas
```

Requires Python 3 with `openpyxl`. Ground truth in `data/ground_truth.json`
is computed independently in Python; the workbook must agree after
recalculation (verified with LibreOffice headless, 7/7 checks PASS).
