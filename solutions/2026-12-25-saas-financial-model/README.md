# SaaS-Style Financial Model — NovaIQ (fictional)

A driver-based Excel financial model for a SaaS business, built as a reference
implementation for a freelance brief asking for a 7-tab model: FY2023–FY2025
actuals, FY2026E–FY2028E projections, revenue / cost / cash-flow tabs and a
KPI dashboard with scenario checks. All company data is fictional.

## What it does

- **Assumptions** — the only inputs (blue cells): opening/new customers, churn
  rate, monthly ARPU, services %, COGS %, CAC, S&M/R&D/G&A cost, D&A, capex,
  working capital, tax rate, opening cash, equity raised. Closing and average
  customers roll forward by formula.
- **Revenue** — subscription revenue (average customers × ARPU × 12), services
  revenue, total, growth, and year-end ARR. Money in INR lakh.
- **Costs** — COGS, gross profit/margin, sales & marketing (new customers × CAC
  + fixed), R&D, G&A, total operating cost.
- **P&L_CashFlow** — EBITDA and margin, EBIT, tax on positive EBIT, PAT,
  free cash flow (EBITDA − tax − capex − working-capital outflow), equity
  raised, and a closing-cash roll-forward that feeds next year's opening cash.
- **UnitEconomics** — annual revenue and gross profit per customer, CAC,
  LTV (annual gross profit ÷ churn rate), LTV/CAC, CAC payback in months,
  net customer growth, and a Rule-of-40 proxy (growth % + EBITDA margin %).
- **Dashboard** — FY2025 actual vs FY2028E KPI table (revenue, ARR, customers,
  margins, PAT, closing cash, LTV/CAC, payback) plus revenue-vs-EBITDA and
  closing-customer charts.
- **Checks** — 7 live tie-outs (customer roll-forward, revenue split, gross
  profit, EBITDA, cash roll, LTV/CAC recomputation, dashboard tie). Must read
  7/7 PASS.

Sample outcome on the fictional inputs: FY2028E revenue ₹3,004.8 lakh,
EBITDA ₹1,005.7 lakh (33.5% margin), closing cash ₹1,483.7 lakh,
4,344 closing customers, LTV/CAC 9.51x, CAC payback 14.0 months. The model
turns EBITDA-positive in FY2026E after three loss-making growth years funded
by ₹1,200 lakh of equity raised across FY2023–FY2026E.

## Scenario use

Copy the file and flex the blue drivers — churn ±2 points, ARPU ±10%,
CAC ±15% — then compare FY2028E revenue, EBITDA margin, closing cash and
LTV/CAC on the Dashboard. Nothing else needs editing; every downstream
number is a formula.

## Run it

```bash
python3 generate.py          # rebuilds saas-financial-model.xlsx + data/ground_truth.json
python3 -m pytest tests/ -q  # structure, formula and ground-truth checks
```

Requires Python 3 and `openpyxl`. Open `saas-financial-model.xlsx` in Excel
or LibreOffice; formulas recalculate on open. `data/inputs.csv` mirrors the
Assumptions inputs and `data/ground_truth.json` holds the independently
computed expected values used by the tests.
