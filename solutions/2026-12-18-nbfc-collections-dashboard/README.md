# NBFC Collections Dashboard — DPD buckets, PAR30, GNPA, promise-to-pay

Reference implementation built around a real freelance brief:
*"Bank & NBFC Debt Recovery"* — recovery support for Indian bank/NBFC
portfolios. The first thing a recovery team needs is not more calls, it
is a trustworthy daily picture of who is overdue, by how much, for how
long, and which promises have already broken. This demo runs on a
fictional loan book (240 accounts, 5 branches, 5 products, 8 collection
agents, invented account codes — no real borrower data) so the method is
auditable end to end; swapping in a real core-banking extract with the
same columns needs no structural change.

## Problem

Collections reviews usually argue about three numbers — PAR30, GNPA and
broken promises-to-pay — because each branch computes them differently
from stale extracts. The fix is one loan book where DPD, bucket and PTP
status are formulas driven by a single as-of date, so every roll-up
reconciles by construction.

## Approach

1. **Loan book** (`data/loans.csv`): one row per account — branch,
   product, agent, outstanding, EMI, overdue, oldest unpaid due date,
   last payment, promise-to-pay date. DPD, DPD bucket
   (Current / 1–30 / 31–60 / 61–90 / 90+), NPA flag (DPD > 90), PTP
   status (Open / Broken / Kept / No PTP) and a recovery-priority score
   (overdue size + DPD weight) are **live formulas**.
2. **Buckets sheet**: accounts, outstanding and overdue per DPD bucket,
   with share of outstanding — the SMA/NPA migration picture at a glance.
3. **Agents sheet**: per-agent book size, overdue, NPA accounts and
   broken PTPs, so allocation and follow-up are evidence-based.
4. **Dashboard**: PAR30 and GNPA (rupees and %), delinquent count,
   broken PTPs, overdue per delinquent account, and a bucket chart.
5. **Checks**: 7 integrity checks (buckets and agents both reconcile to
   the loan book, NPA = 90+ bucket, current accounts carry no overdue)
   that must all read PASS.

## Workbook (`nbfc-collections-dashboard.xlsx`)

Guide · Loan_Book · Buckets · Agents · Dashboard · Checks.
No macros, no external links; paste the fresh overdue extract, copy the
formulas down, move the as-of date, record recoveries against Overdue —
the daily recovery pack is done, and the priority column tells each
agent whom to call first.

## Run it

```bash
python3 make_data.py     # regenerate the fictional loan book (seeded)
python3 generate.py      # build the workbook
python3 -m pytest tests/ # LibreOffice recalc vs Python ground truth
```

Requires `openpyxl`; tests additionally use LibreOffice headless.
