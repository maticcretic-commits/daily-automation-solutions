# Fixed-Rate Loan Amortisation Pack

Reference implementation for a fixed-rate loan amortisation schedule in
Excel: EMI per loan, a full instalment-by-instalment schedule, monthly
portfolio cash flow, and product/branch breakdowns. All data is fictional
(a 60-loan book across 5 branches and 5 products).

## Problem

A lender needs a trustworthy amortisation schedule: the EMI must follow
from principal, fixed rate and tenure; interest must be charged on the
opening balance each month; the principal component must grow as the
balance falls; and the final instalment must close the loan exactly to
zero — no residual paisa, no negative balance. Portfolio views (cash due
each month, exposure by product and branch) must tie back to the same
schedule, not to a second hand-built table.

## Approach

- `generate.py` builds the fictional loan book (`data/loans.csv`),
  computes the ground-truth schedule in Python (`data/ground_truth.json`),
  and writes `loan-amortisation.xlsx` where **every figure is a live
  Excel formula**:
  - **Loans** — EMI via the standard annuity formula
    `P·r·(1+r)^n / ((1+r)^n − 1)` (r = annual rate / 1200), total interest
    and total payable pulled from the schedule with `SUMIF`.
  - **Schedule** — one row per instalment: due date via `EDATE`, opening
    balance chained from the previous closing, interest =
    `ROUND(opening × rate / 1200, 2)`, principal = EMI − interest capped
    at the opening balance so the last instalment closes exactly to zero.
  - **Monthly_Cashflow** — instalments due and cash inflow / interest /
    principal split per month via `COUNTIFS`/`SUMIFS` on due dates.
  - **By_Product / By_Branch** — loan count, principal, EMI and share via
    `COUNTIF`/`SUMIF`.
  - **Dashboard** — loan count, total principal, weighted-average rate,
    average tenure, total EMI, total interest/payable, peak cash-flow
    month, plus two native charts.
  - **Checks** — 7 integrity checks (schedule principal = loan principal,
    payable = principal + interest, monthly cash flow ties, product and
    branch totals tie, schedule rows = sum of tenures, interest ties),
    each showing PASS/FAIL live.
- Editing principal, rate, tenure or start date on **Loans** flows through
  the EMI, schedule and every summary.

## Run

```bash
python3 generate.py            # rebuilds data/ + loan-amortisation.xlsx
python3 tests/test_generate.py # 3/3 tests: schedules close to zero,
                               # ground truth ties, workbook formulas present
```

Requires Python 3 with `openpyxl`. The workbook was also recalculated
headlessly in LibreOffice and matched the Python ground truth exactly,
with zero formula errors and all 7 checks PASS.
