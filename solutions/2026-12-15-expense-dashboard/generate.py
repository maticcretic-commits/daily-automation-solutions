"""ExpensePulse: raw expense vouchers -> formula-driven Excel expense dashboard.

Every reported figure is a live Excel formula (SUMIFS/COUNTIFS/AVERAGEIFS)
over Raw_Expenses / Budget, so pasting new vouchers refreshes the workbook.
No macros. Built for the 'Excel Expense Dashboard Reporting' brief shape.
"""
import csv, os
from datetime import date
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.formatting.rule import CellIsRule
from openpyxl.chart import BarChart, LineChart, PieChart, Reference

BASE = os.path.dirname(os.path.abspath(__file__))
HDR = PatternFill("solid", fgColor="1F4E79"); HF = Font(bold=True, color="FFFFFF")
BOLD = Font(bold=True); MONEY = '#,##0'; PCT = '0.0%'

def load(name):
    with open(os.path.join(BASE, "data", name), newline="") as f:
        return list(csv.DictReader(f))

def head(ws, row, vals):
    for i, v in enumerate(vals, 1):
        c = ws.cell(row=row, column=i, value=v); c.fill = HDR; c.font = HF
        c.alignment = Alignment(horizontal="center")

def build(out=None):
    exp, bud = load("expenses.csv"), load("budgets.csv")
    months = sorted({r["month"] for r in bud})
    cats = sorted({r["category"] for r in bud})
    depts = sorted({r["department"] for r in exp})
    vendors = sorted({r["vendor"] for r in exp})
    wb = Workbook()

    g = wb.active; g.title = "Guide"
    g["A1"] = "ExpensePulse — Excel Expense Dashboard"; g["A1"].font = Font(bold=True, size=14)
    for i, t in enumerate([
        "Paste new vouchers into Raw_Expenses (columns A:F); Month/Quarter formulas are pre-filled with headroom.",
        "Edit monthly category budgets on Budget. Monthly/Category/Department/Vendor/Dashboard all recalculate.",
        "Dashboard focus month is cell B2 (YYYY-MM). Checks must all read PASS.",
        "Fictional seeded data (Apr-Sep 2026, INR) — replace with client exports.", ], 3):
        g.cell(row=i, column=1, value=t)
    g.column_dimensions["A"].width = 110

    ws = wb.create_sheet("Raw_Expenses")
    head(ws, 1, ["Date", "Category", "Department", "Vendor", "Amount", "Mode", "Month", "Quarter"])
    n = len(exp); last = n + 500  # headroom
    for i, r in enumerate(exp, 2):
        y, m, d = map(int, r["date"].split("-"))
        ws.cell(row=i, column=1, value=date(y, m, d)).number_format = "yyyy-mm-dd"
        ws.cell(row=i, column=2, value=r["category"]); ws.cell(row=i, column=3, value=r["department"])
        ws.cell(row=i, column=4, value=r["vendor"]); ws.cell(row=i, column=5, value=float(r["amount"])).number_format = MONEY
        ws.cell(row=i, column=6, value=r["mode"])
    for i in range(2, last + 1):
        ws.cell(row=i, column=7, value=f'=IF($A{i}="","",TEXT($A{i},"yyyy-mm"))')
        ws.cell(row=i, column=8, value=f'=IF($A{i}="","","Q"&INT((MONTH($A{i})-1)/3)+1)')
    ws.freeze_panes = "A2"; ws.auto_filter.ref = f"A1:H{n+1}"
    for col, w in zip("ABCDEFGH", [12, 18, 14, 18, 14, 10, 10, 10]): ws.column_dimensions[col].width = w
    R = f"Raw_Expenses!$G$2:$G${last}"; AMT = f"Raw_Expenses!$E$2:$E${last}"
    CAT = f"Raw_Expenses!$B$2:$B${last}"; DEP = f"Raw_Expenses!$C$2:$C${last}"; VEN = f"Raw_Expenses!$D$2:$D${last}"

    ws = wb.create_sheet("Budget"); head(ws, 1, ["Month", "Category", "Budget"])
    for i, r in enumerate(bud, 2):
        ws.cell(row=i, column=1, value=r["month"]); ws.cell(row=i, column=2, value=r["category"])
        ws.cell(row=i, column=3, value=float(r["budget"])).number_format = MONEY
    blast = len(bud) + 200
    BM, BC, BA = f"Budget!$A$2:$A${blast}", f"Budget!$B$2:$B${blast}", f"Budget!$C$2:$C${blast}"
    ws.freeze_panes = "A2"

    ws = wb.create_sheet("Monthly")
    head(ws, 1, ["Month", "Actual", "Budget", "Variance", "Variance %", "Vouchers", "Avg Voucher"])
    for i, mk in enumerate(months, 2):
        ws.cell(row=i, column=1, value=mk)
        ws.cell(row=i, column=2, value=f"=SUMIFS({AMT},{R},$A{i})").number_format = MONEY
        ws.cell(row=i, column=3, value=f"=SUMIFS({BA},{BM},$A{i})").number_format = MONEY
        ws.cell(row=i, column=4, value=f"=$B{i}-$C{i}").number_format = MONEY
        ws.cell(row=i, column=5, value=f'=IF($C{i}=0,0,$D{i}/$C{i})').number_format = PCT
        ws.cell(row=i, column=6, value=f"=COUNTIFS({R},$A{i})")
        ws.cell(row=i, column=7, value=f'=IF($F{i}=0,0,$B{i}/$F{i})').number_format = MONEY
    tr = len(months) + 2
    ws.cell(row=tr, column=1, value="TOTAL").font = BOLD
    for col in "BCDF":
        ws.cell(row=tr, column=ord(col)-64, value=f"=SUM({col}2:{col}{tr-1})").font = BOLD
        if col != "F": ws.cell(row=tr, column=ord(col)-64).number_format = MONEY
    ws.cell(row=tr, column=5, value=f"=IF(C{tr}=0,0,D{tr}/C{tr})").number_format = PCT
    ws.conditional_formatting.add(f"E2:E{tr-1}", CellIsRule(operator="greaterThan", formula=["0.05"],
        fill=PatternFill("solid", fgColor="FCE4E4"), font=Font(color="9C0006")))

    def rollup(title, keys, crit_range, with_budget=False):
        ws = wb.create_sheet(title)
        cols = [title[:-1] if title.endswith("s") else title, "Actual", "Share %", "Vouchers"] + (["Budget", "Variance %"] if with_budget else [])
        head(ws, 1, cols)
        for i, k in enumerate(keys, 2):
            ws.cell(row=i, column=1, value=k)
            ws.cell(row=i, column=2, value=f"=SUMIFS({AMT},{crit_range},$A{i})").number_format = MONEY
            ws.cell(row=i, column=3, value=f"=IF(SUM({AMT})=0,0,$B{i}/SUM({AMT}))").number_format = PCT
            ws.cell(row=i, column=4, value=f"=COUNTIFS({crit_range},$A{i})")
            if with_budget:
                ws.cell(row=i, column=5, value=f"=SUMIFS({BA},{BC},$A{i})").number_format = MONEY
                ws.cell(row=i, column=6, value=f"=IF($E{i}=0,0,($B{i}-$E{i})/$E{i})").number_format = PCT
        ws.column_dimensions["A"].width = 22
        return ws
    rollup("Category", cats, CAT, with_budget=True)
    rollup("Department", depts, DEP)
    rollup("Vendor", vendors, VEN)

    ws = wb.create_sheet("Checks"); head(ws, 1, ["#", "Check", "Value", "Result"])
    mtr = len(months) + 2
    checks = [
        ("Monthly actual = raw total", f"=Monthly!B{mtr}-SUM({AMT})"),
        ("Category actual = raw total", f"=SUM(Category!B2:B{len(cats)+1})-SUM({AMT})"),
        ("Department actual = raw total", f"=SUM(Department!B2:B{len(depts)+1})-SUM({AMT})"),
        ("Vendor actual = raw total", f"=SUM(Vendor!B2:B{len(vendors)+1})-SUM({AMT})"),
        ("Monthly budget = budget total", f"=Monthly!C{mtr}-SUM({BA})"),
        ("Voucher count = raw count", f"=Monthly!F{mtr}-COUNT({AMT})"),
    ]
    for i, (name, f) in enumerate(checks, 2):
        ws.cell(row=i, column=1, value=i - 1); ws.cell(row=i, column=2, value=name)
        ws.cell(row=i, column=3, value=f).number_format = '#,##0.00'
        ws.cell(row=i, column=4, value=f'=IF(ABS($C{i})<0.01,"PASS","FAIL")')
    ws.column_dimensions["B"].width = 38

    ws = wb.create_sheet("Dashboard")
    ws["A1"] = "ExpensePulse Dashboard"; ws["A1"].font = Font(bold=True, size=14)
    ws["A2"] = "Focus month (YYYY-MM)"; ws["B2"] = months[-1]; ws["B2"].font = BOLD
    kpis = [
        ("Total actual (all months)", f"=SUM({AMT})", MONEY),
        ("Total budget (all months)", f"=SUM({BA})", MONEY),
        ("Overall variance %", f"=IF(B5=0,0,(B4-B5)/B5)", PCT),
        ("Focus-month actual", f"=SUMIFS({AMT},{R},$B$2)", MONEY),
        ("Focus-month budget", f"=SUMIFS({BA},{BM},$B$2)", MONEY),
        ("Focus-month variance %", "=IF(B8=0,0,(B7-B8)/B8)", PCT),
        ("Vouchers", f"=COUNT({AMT})", '#,##0'),
        ("Avg voucher", "=IF(B10=0,0,B4/B10)", MONEY),
    ]
    for i, (label, f, fmt) in enumerate(kpis, 4):
        ws.cell(row=i, column=1, value=label).font = BOLD
        ws.cell(row=i, column=2, value=f).number_format = fmt
    ws.column_dimensions["A"].width = 30; ws.column_dimensions["B"].width = 18
    c1 = LineChart(); c1.title = "Monthly actual vs budget"
    c1.add_data(Reference(wb["Monthly"], min_col=2, max_col=3, min_row=1, max_row=len(months)+1), titles_from_data=True)
    c1.set_categories(Reference(wb["Monthly"], min_col=1, min_row=2, max_row=len(months)+1)); ws.add_chart(c1, "D4")
    c2 = BarChart(); c2.title = "Actual by category"
    c2.add_data(Reference(wb["Category"], min_col=2, min_row=1, max_row=len(cats)+1), titles_from_data=True)
    c2.set_categories(Reference(wb["Category"], min_col=1, min_row=2, max_row=len(cats)+1)); ws.add_chart(c2, "D20")
    c3 = PieChart(); c3.title = "Share by department"
    c3.add_data(Reference(wb["Department"], min_col=2, min_row=1, max_row=len(depts)+1), titles_from_data=True)
    c3.set_categories(Reference(wb["Department"], min_col=1, min_row=2, max_row=len(depts)+1)); ws.add_chart(c3, "L4")

    out = out or os.path.join(BASE, "expense-dashboard.xlsx")
    wb.save(out); return out

if __name__ == "__main__":
    print(build())
