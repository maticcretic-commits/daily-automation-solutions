# DPDP ROPA + DFD Register

A working Record of Processing Activities (ROPA) and Data Flow Diagram
(DFD) inventory for a small lender, built as a single formula-driven Excel
workbook — the register a DPDP compliance review starts from.

**Sample:** fictional "Sample NBFC Ltd" — 18 processing activities
(KYC, credit bureau, disbursement, collections, payroll, CCTV, marketing,
fraud monitoring, RBI reporting…), 14 mapped data flows, 8 processors,
10 data-principal rights requests. No real personal data.

## What's inside (`dpdp-ropa-register.xlsx`)

| Sheet | What it does |
|---|---|
| `Guide` | How to use and extend the register |
| `ROPA` | One row per processing activity: purpose, data categories, subjects, lawful basis, sensitivity, volume, retention, owner, review date. Risk score/band and flags (no lawful basis, review overdue, cross-border) are **live formulas** |
| `Data_Flows` | One row per data flow (source → destination, channel, encryption) — the tabular backbone you draw DFDs from; unencrypted flows flag automatically |
| `Processors` | Every vendor touching personal data, with DPA signed/expiry and overseas flags |
| `Rights_Log` | Access / correction / erasure / grievance requests; due date = received + 30 days, SLA-overdue flags are formulas |
| `Dashboard` | 13 KPIs (COUNTIFS over the raw sheets) + activities-by-department chart; change the as-of date and every overdue flag recalculates |
| `Checks` | 5 integrity checks — all must read PASS |

The sample deliberately contains findings a reviewer should catch: one
activity with no lawful basis recorded (insurance cross-sell referrals,
shared by unencrypted email), two processors without a signed DPA, one
expired DPA, four overdue activity reviews, and rights requests past the
30-day SLA. The dashboard surfaces all of them without anyone re-typing a
number.

## Run it

```bash
python3 make_data.py   # regenerate fictional sample CSVs + ground truth
python3 generate.py    # build dpdp-ropa-register.xlsx
python3 -m pytest tests/ -q   # LibreOffice-recalc vs independent ground truth
```

Requires `openpyxl`; tests additionally use LibreOffice headless to prove
the formulas compute the same numbers as an independent Python model.
The workbook also imports cleanly into Google Sheets (File → Import).

## Adapt it to your organisation

Replace the rows in `data/*.csv` (or paste straight into the raw sheets —
keep the formula columns), set your departments/owners/review dates, and
the dashboard follows. Risk score = sensitivity (1–3) × volume band;
tune the bands in `generate.py` to your risk appetite.

*Template and sample only — not legal advice. Confirm DPDP obligations
for your facts with qualified counsel.*
