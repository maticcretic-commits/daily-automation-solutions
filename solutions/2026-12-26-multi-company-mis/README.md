# Multi-Company MIS — Receivables, Payables, Ageing & GST/TDS Summary

**Problem.** A bookkeeping client running several companies (e.g. in TallyPrime, with
GST/TDS, receivables/payables and reconciliations per company) still has no single view
of who owes what, what is overdue, and the GST/TDS position company by company. Owners
end up chasing ageing in their head or in disconnected exports.

**Solution.** One editable Excel workbook. Paste invoice/bill exports into the
`Receivables` and `Payables` sheets; everything else is live formulas:

- **Receivables / Payables** — 180 + 140 fictional documents across 3 companies, with
  formula-driven Outstanding, Status (SETTLED / PART-PAID / OPEN / OVERDUE) and
  Days Overdue, driven by a single as-of date.
- **Company_MIS** — per-company receivable/payable outstanding and overdue, net
  position, output vs input GST, net GST payable, and TDS deducted (all `SUMIFS`).
- **Ageing** — outstanding split into not-yet-due / 1–30 / 31–60 / 61–90 / 90+ day
  buckets for both ledgers, with document counts.
- **Dashboard** — 9 KPIs plus two native charts (outstanding by company, ageing).
- **Checks** — 7 formula checks tying every summary back to Python ground truth.

Change `Dashboard!B2` (as-of date) and statuses, ageing, KPIs and checks all move.

## Run it

```bash
python3 generate.py            # rebuilds workbook + data/ from a fixed seed
python3 -m pytest tests/ -q    # structure + ground-truth tests
```

Requires `openpyxl`. All data is fictional; no client data is used anywhere.
Reference implementation / demo built from a public job listing's problem shape.
