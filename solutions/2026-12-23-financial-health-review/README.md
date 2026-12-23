# Three-Year Financial Health Review

A formula-driven Excel workbook that turns three years of balance sheet,
income statement and cash-flow lines into a financial-health review:
liquidity, leverage, coverage, profitability, working-capital efficiency,
cash quality and a private-firm Altman Z'' score — with rule-based risk
flags and integrity checks that prove the statements tie.

Built as a reference implementation for a "three-year financial health
review" brief (balance sheets, income statements and cash-flow statements
provided by the client). All sample data is fictional
("Meridian Components Inc.", USD thousands).

## How to use

1. Open `financial-health-review.xlsx`, sheet **Inputs**.
2. Replace the blue cells with the client's three years of statements.
   Everything else — derived lines, ratios, trends, flags, dashboard,
   charts — recalculates from live formulas. Nothing is hard-coded.
3. Read **Dashboard** for the headline KPIs, **Risk Flags** for the
   rule-based verdicts (thresholds printed beside each flag),
   **Ratios** / **Trends** for the audit trail, and **Checks** to confirm
   the statements balance and cash ties year to year.

## What the sample shows

Revenue grows about 12% a year, yet gross margin compresses 35% → 30%,
receivables and inventory absorb the cash, short-term debt funds the gap,
interest coverage falls 5.7x → 2.4x and Altman Z'' slides 4.7 → 3.6 toward the grey
zone — growth that is quietly consuming liquidity. That pattern (profitable
but cash-hungry) is exactly what the flags are tuned to surface.

## Rebuild / verify

```bash
python3 generate.py            # rebuild workbook + data/ground_truth.json
python3 tests/test_generate.py # LibreOffice recalc vs Python ground truth
```

Requires Python 3 + openpyxl; the test also uses LibreOffice headless to
recalculate every formula and compare against independent Python maths
(7/7 integrity checks, dashboard KPIs, zero formula errors).

## Method notes

- Altman Z'' uses the private-firm coefficients
  (6.56·WC/TA + 3.26·RE/TA + 6.72·EBIT/TA + 1.05·Equity/Liabilities);
  zones: <1.1 distress, 1.1–2.6 grey, >2.6 safe. It is a screening score,
  not a credit decision.
- Ratio denominators use year-end balances (no averaging), stated so a
  reviewer can reproduce every figure from the Inputs sheet alone.
- Flags are transparent rules with printed thresholds — adjust the
  thresholds to the client's sector before drawing conclusions.
