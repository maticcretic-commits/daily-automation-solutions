# Excel Payment Recap

Reference implementation for a common client request: turn a messy
payment-history export into a monthly recap with totals, counts, averages
and client breakdowns — without hard-coded numbers.

All data is fictional (2026, 12 invented clients). No real client data.

## Problem

Payment exports arrive with mixed date formats, client-name aliases,
currency symbols in amount fields, duplicate rows, blanks and reversals.
A recap built by hand breaks on the next paste.

## Approach

1. `generate.py` builds a messy export (`data/messy_payments.csv`, 776 rows),
   then cleans it: standardises dates/clients/methods, strips currency
   formatting, and logs every rejected row with a reason (35 rejects:
   18 duplicates, 6 missing amounts, 4 invalid dates, 4 non-positive
   amounts, 3 missing clients).
2. The workbook (`payment-recap.xlsx`, 8 sheets) keeps 741 clean payments
   on `Payments` with a formula `Month` column (300 rows of headroom for
   appended data). `Monthly_Recap`, `By_Client` and `By_Method` are pure
   `SUMIF`/`COUNTIF` formulas; `Dashboard` shows 10 KPIs and 2 native
   charts; `Rejects_Log` is the audit trail; `Checks` ties every total
   back to Python ground truth (`data/ground_truth.json`) — 7/7 PASS.
3. Headline figures: ₹1,42,81,222.34 collected across 741 payments
   (average ₹19,272.90, largest ₹1,17,608.25); best month 2026-11
   (₹15,27,585.62); top client Meera Retail (₹19,60,707.11).

## Run

```bash
pip install openpyxl
python3 generate.py          # rebuilds data + workbook, prints ground truth
python3 tests/test_generate.py
```

## Refresh with new data

Paste new cleaned payments into `Payments` columns A:E. The `Month`
formula and all summaries update automatically.
