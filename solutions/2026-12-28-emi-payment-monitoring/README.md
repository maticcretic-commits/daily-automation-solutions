# EMI Payment Monitoring Pack

A working demo for loan/EMI monitoring briefs: a loan book in, a
decision-ready monitoring pack out — who is due, who is overdue, what
reminder to send today, and where the collection risk sits. Every figure
is a live formula tied to one as-of date.

## The problem

EMI due dates live in a lending portal or a register. Reminders go out
late, overdue accounts surface after the month closes, and nobody can say
how much EMI is at risk this week. The usual fix — sharing portal logins
with an automation script — is a credential risk no lender should take.

## What this builds

`generate.py` creates a fictional 80-loan book (5 branches, 5 products,
due dates from 42 days overdue to 20 days ahead) and builds
`emi-payment-monitoring.xlsx`:

- **Guide** — the as-of date cell that drives the whole pack, plus how
  to paste a real loan book in.
- **Dashboard** — 13 KPIs (outstanding, EMI this cycle, demand raised, collected,
  collection efficiency, overdue count/amount/share, due-next-7-days,
  escalations, queue size) and two native charts: loans by DPD bucket,
  overdue EMI by branch.
- **Loan_Book** — the only input sheet (columns A:I). Days_To_Due, DPD,
  Bucket (Current / 1–30 / 31–60 / 60+), Reminder_Action (escalate /
  call + WhatsApp / WhatsApp / SMS / monitor) and Amount_At_Risk are
  pre-filled formulas with headroom to row 400.
- **Reminder_Queue** — the urgency-sorted action worklist (escalations
  first) with a ready-to-send message draft per borrower. Cells link
  back to Loan_Book, so marking a loan paid clears it everywhere.
  The pack never logs into a portal and never sends messages itself —
  reminders go from the lender's own approved channel.
- **By_Branch** — live `SUMIFS`/`COUNTIFS`: outstanding, EMI, collected,
  collection efficiency, overdue and due-next-7-days per branch.
- **By_Bucket** — DPD bucket counts, outstanding and EMI at risk for
  portfolio-at-risk reporting.
- **Checks** — 7 integrity checks (tie-outs between sheets, collected +
  at-risk = total EMI, no blank paid flags). Must read 7/7 PASS.

## Run it

```bash
python3 generate.py            # writes data/ + emi-payment-monitoring.xlsx
python3 -m pytest tests/ -q    # structure + LibreOffice recalc vs ground truth (if pytest installed)
```

Requires `openpyxl`. Sample data is fictional; amounts are in INR.
`data/ground_truth.json` holds the independently computed Python totals
the workbook formulas must reproduce (verified by LibreOffice headless
recalc in the test suite).
