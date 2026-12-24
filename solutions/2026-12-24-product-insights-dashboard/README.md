# Excel Dashboard for Product Insights

A refreshable, formula-driven Excel dashboard that turns one retail sales
file into product insight: revenue and profit by product with an ABC
ranking, category / month / region cuts, discount leakage, a KPI dashboard
with native charts, and integrity checks proving every cut reconciles to
the sales total.

Built as a reference implementation for an "interactive Excel retail-sales
dashboard from one sales file, by product/category/customer, refreshable"
brief. All sample data is fictional (600 orders, 12 products, 4 regions,
INR, Jul–Dec 2026).

## How to use

1. Open `product-insights-dashboard.xlsx`, sheet **Sales**.
2. Paste new rows into columns A:J (blue). Revenue (K), profit (L) and
   month (M) are formulas pre-filled to row 1201, and every summary uses
   full-range formulas — new rows flow through with no edits.
3. Read **Dashboard** for KPIs, **By_Product** for the ABC ranking
   (A = cumulative 80% of revenue, B to 95%, C the tail),
   **By_Category / By_Month / By_Region** for the cuts, and **Checks**
   to confirm all cuts tie to the Sales total.

## Rebuild / verify

```bash
python3 generate.py            # rebuild workbook + data/sales_sample.csv + ground truth
python3 tests/test_generate.py # LibreOffice recalc vs Python ground truth
```

Requires Python 3 + openpyxl; the test also uses LibreOffice headless to
recalculate every formula and compare against independent Python maths
(7/7 integrity checks, dashboard KPIs, all 12 product rows, zero errors).

## Method notes

- Revenue = units × list price × (1 − discount), rounded per order;
  profit = revenue − units × unit cost. Discount leakage (list value
  minus revenue) is reported as its own KPI so promotional cost is visible.
- ABC classes are cumulative-revenue rules with printed thresholds;
  products are ranked at build time — re-sort By_Product after a large
  data change before reading the classes.
- Plain A1 ranges with headroom (no structured Table references), so the
  workbook recalculates identically in Excel and LibreOffice.
