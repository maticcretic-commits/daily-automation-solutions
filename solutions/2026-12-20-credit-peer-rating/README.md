# Credit Peer Benchmark & Internal Rating

Working demo built around a live Freelancer lead found on 20 Dec 2026:
*"Expert review of draft financial-analysis guidance: Peer comparison and
lending-policy matching (Excel, 171 items)"* and its sibling on risk register
and internal credit rating (168 items), from a Riyadh client welcoming
CA / bank credit analysts in India.

Instead of reviewing guidance in the abstract, this builds the working core
such guidance describes — so every rule can be tested against numbers.

## What it does

- **Borrowers** — 24 fictional borrowers in 4 peer groups (Manufacturing,
  Trading, Services, NBFC-MFI). Yellow cells are inputs; six ratios
  (EBITDA margin, D/E, interest cover, current ratio, Debt/EBITDA, ROCE)
  are live formulas.
- **Peer_Benchmark** — live `MEDIAN` of every ratio per peer group.
- **Rating** — weighted internal scorecard: leverage 25%, interest cover
  25%, margin 20%, liquidity 15%, qualitative 15% → score /100 and grade
  (A / BBB / BB / B / C).
- **Policy_Checks** — five lending-policy rules per borrower
  (D/E ≤ 2, cover ≥ 1.5×, current ≥ 1.1, Debt/EBITDA ≤ 4×, margin ≥ 5%),
  breach count and an Eligible YES/NO flag.
- **Dashboard** — portfolio KPIs, grade distribution and policy-eligibility
  charts, all formula-wired.
- **Checks** — 7 integrity checks that must all read PASS.

No macros, no hard-coded results: change any yellow input and ratios,
medians, grades and policy flags update.

## Run

```bash
python3 make_data.py     # regenerate fictional borrower data (seeded)
python3 generate.py      # build credit-peer-rating.xlsx
python3 -m pytest tests/ -q   # or run the test functions directly
```

Tests recalculate the workbook headlessly in LibreOffice and compare
dashboard, peer-median and eligibility figures against independent
Python ground truth.

All data is fictional and generated locally; no client data is used.
