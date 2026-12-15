# ExpensePulse — Excel Expense Dashboard Reporting

A working reference implementation for the "Excel Expense Dashboard Reporting"
brief shape: raw expense vouchers in, a refreshable expense dashboard out.
Every reported figure is a live Excel formula — paste new vouchers and the
whole workbook updates. No macros.

## Sheets
- **Guide** — how to refresh and hand over.
- **Raw_Expenses** — voucher rows (date, category, department, vendor, amount,
  mode) with formula Month/Quarter columns pre-filled 500 rows past the data.
- **Budget** — monthly budget by category (editable).
- **Monthly** — actual vs budget, variance ₹ and %, voucher count, average
  voucher; >5% over-budget months highlight red.
- **Category / Department / Vendor** — SUMIFS rollups with share % (Category
  also budget + variance %).
- **Checks** — six reconciliation checks (every rollup ties to the raw total).
- **Dashboard** — focus-month selector, 8 KPIs, monthly actual-vs-budget line
  chart, category bar chart, department share pie chart (native Excel charts).

## Run
```bash
python3 make_data.py    # regenerate the fictional seeded data (Apr-Sep 2026, INR)
python3 generate.py     # builds expense-dashboard.xlsx
python3 tests/test_generate.py   # LibreOffice headless recalc vs Python ground truth
```
Requires `openpyxl`; tests also use LibreOffice (`soffice`) if available.

Data is fictional and seeded for reproducibility — swap `data/*.csv` for a
client export with the same columns.
