# Bank Digitalization Index — text mining + PCA

Reference implementation built around a real freelance brief: *"Bank
Digitalization Index from 3,300 annual reports (text mining + PCA)"*.
This demo runs the full pipeline on 36 fictional bank annual-report
excerpts so the method is auditable end to end; swapping in real extracted
report text scales it to thousands of reports unchanged.

## Problem
Measuring how "digital" a bank is from its annual report: disclosure
emphasis across mobile, payments, AI, cloud/APIs, cybersecurity, analytics,
fintech partnerships and digital onboarding has to be turned into one
defensible, reproducible index — not a hand-waved score.

## Approach
1. **Dictionary scoring** (`make_data.py` / `data/dictionary.csv`): keyword
   sets per dimension; mentions counted by regex, normalised per 1,000 words
   so long reports do not win by length.
2. **Standardisation**: each dimension z-scored across banks.
3. **PCA** (`generate.py`, pure Python power iteration — no numpy needed):
   first principal component weights the dimensions by how they co-move;
   loadings and variance explained are reported, not hidden.
4. **Index**: PC1 rescaled 0–100, with rank and quartile per bank.

## Workbook (`bank-digitalization-index.xlsx`)
Guide · Reports (source excerpts) · Dictionary · Scores (z-scores with
**live-formula** PC1, index, rank, quartile) · PCA (means, std devs, PC1
weights — edit a weight and ranks update) · Dashboard (formula KPIs +
top-10 chart) · Checks (must all read PASS).

## Run it
```bash
python3 make_data.py     # regenerate the fictional sample (seeded)
python3 generate.py      # mine, run PCA, build the workbook
python3 -m pytest tests/ # LibreOffice recalc vs Python ground truth
```
Requires `openpyxl`; tests additionally use LibreOffice headless.

## Caveat
Mention frequency measures disclosure emphasis, not capability. Before
using such an index for decisions, validate it against hard metrics
(digital transaction share, active app users, digital onboarding share)
and sensitivity-test the dictionary.
