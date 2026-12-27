#!/usr/bin/env python3
"""Budget vs Actual — Monthly Financial Reporting Pack.

Built around a real freelance brief type: ongoing Excel financial reporting —
analyse raw financial data, maintain accurate workbooks, present findings in
clear reports for decision-making.

Fictional company, Jan-Dec 2026. Raw monthly budget/actual lines feed live
SUMIFS formulas: monthly P&L (budget vs actual), category variance table,
KPI dashboard with native charts, and integrity checks. Paste new months
into Raw_Data (formulas pre-filled with headroom) and every report updates.
All figures in INR.
"""
import csv, json, os, random
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Font, PatternFill
from openpyxl.formatting.rule import CellIsRule
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
MONTHS = ["2026-%02d" % m for m in range(1, 13)]
# category, type, base monthly budget (INR), monthly growth, actual volatility
LINES = [
    ("Product Sales", "Revenue", 1450000, 0.018, 0.09),
    ("Services", "Revenue", 420000, 0.025, 0.12),
    ("Other Income", "Revenue", 35000, 0.0, 0.35),
    ("Cost of Goods Sold", "COGS", 980000, 0.016, 0.08),
    ("Salaries", "Opex", 385000, 0.008, 0.02),
    ("Rent", "Opex", 85000, 0.0, 0.0),
    ("Marketing", "Opex", 120000, 0.02, 0.22),
    ("Utilities", "Opex", 42000, 0.005, 0.10),
    ("Travel", "Opex", 38000, 0.01, 0.30),
    ("Other Opex", "Opex", 55000, 0.005, 0.18),
]
HEADROOM = 360  # pre-filled formula rows in Raw_Data (3 years of lines)
NAVY = PatternFill("solid", fgColor="1F3864")
WHITE_BOLD = Font(color="FFFFFF", bold=True)
BOLD = Font(bold=True)
INR = '#,##0'
PCT = '0.0%'

def make_rows():
    rng = random.Random(20261227)
    rows = []
    for mi, month in enumerate(MONTHS):
        seasonal = 1 + 0.10 * ((mi % 12) in (9, 10)) - 0.06 * (mi == 1)
        for cat, typ, base, growth, vol in LINES:
            budget = round(base * (1 + growth) ** mi * (seasonal if typ == "Revenue" else 1))
            actual = round(budget * (1 + rng.uniform(-vol, vol)))
            rows.append({"month": month, "category": cat, "type": typ,
                         "budget": budget, "actual": actual})
    return rows

def ground_truth(rows=None):
    rows = rows or make_rows()
    def total(typ, field):
        return sum(r[field] for r in rows if r["type"] == typ)
    rev_a, rev_b = total("Revenue", "actual"), total("Revenue", "budget")
    cogs_a, opex_a = total("COGS", "actual"), total("Opex", "actual")
    ebitda_a = rev_a - cogs_a - opex_a
    ebitda_b = rev_b - total("COGS", "budget") - total("Opex", "budget")
    monthly_rev_a = [sum(r["actual"] for r in rows if r["month"] == m and r["type"] == "Revenue") for m in MONTHS]
    best = MONTHS[monthly_rev_a.index(max(monthly_rev_a))]
    return {"rows": len(rows), "revenue_actual": rev_a, "revenue_budget": rev_b,
            "revenue_var_pct": rev_a / rev_b - 1, "cogs_actual": cogs_a,
            "gross_margin_pct": (rev_a - cogs_a) / rev_a, "opex_actual": opex_a,
            "ebitda_actual": ebitda_a, "ebitda_budget": ebitda_b,
            "ebitda_margin_pct": ebitda_a / rev_a, "best_month": best,
            "monthly_revenue_actual": monthly_rev_a}

def header(ws, row, values, widths=None):
    for c, v in enumerate(values, 1):
        cell = ws.cell(row=row, column=c, value=v)
        cell.fill, cell.font = NAVY, WHITE_BOLD
    if widths:
        for c, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(c)].width = w
    ws.freeze_panes = ws.cell(row=row + 1, column=1).coordinate

def build(out=None):
    rows = make_rows()
    gt = ground_truth(rows)
    wb = Workbook()

    ws = wb.active; ws.title = "Guide"
    ws.column_dimensions["A"].width = 110
    for i, t in enumerate([
        "Budget vs Actual — Monthly Financial Reporting Pack (fictional data, INR)",
        "",
        "HOW TO USE: paste/append monthly lines into Raw_Data columns A-E "
        "(Month YYYY-MM, Category, Type Revenue/COGS/Opex, Budget, Actual).",
        "Variance columns F-G are pre-filled formulas with headroom — do not type over them.",
        "Monthly_PL, By_Category and Dashboard are 100% live SUMIFS formulas; they update on paste.",
        "Checks sheet must read 7/7 PASS before the pack is shared. Red variance = adverse "
        "(revenue below budget, or cost above budget).",
    ], 1):
        ws.cell(row=i, column=1, value=t).font = BOLD if i == 1 else Font()

    ws = wb.create_sheet("Raw_Data")
    header(ws, 1, ["Month", "Category", "Type", "Budget (INR)", "Actual (INR)",
                   "Variance (INR)", "Variance %"], [12, 24, 12, 16, 16, 16, 12])
    for i in range(HEADROOM):
        r = i + 2
        if i < len(rows):
            d = rows[i]
            ws.cell(row=r, column=1, value=d["month"])
            ws.cell(row=r, column=2, value=d["category"])
            ws.cell(row=r, column=3, value=d["type"])
            ws.cell(row=r, column=4, value=d["budget"]).number_format = INR
            ws.cell(row=r, column=5, value=d["actual"]).number_format = INR
        ws.cell(row=r, column=6, value=f'=IF(D{r}="","",E{r}-D{r})').number_format = INR
        ws.cell(row=r, column=7, value=f'=IF(OR(D{r}="",D{r}=0),"",E{r}/D{r}-1)').number_format = PCT
    ws.auto_filter.ref = f"A1:G{HEADROOM + 1}"

    last = HEADROOM + 1
    def sumifs(field_col, type_val, month=None):
        crit = f'Raw_Data!$C$2:$C${last},"{type_val}"'
        if month:
            crit += f',Raw_Data!$A$2:$A${last},$A{{row}}'
        return f'=SUMIFS(Raw_Data!${field_col}$2:${field_col}${last},{crit})'

    ws = wb.create_sheet("Monthly_PL")
    header(ws, 1, ["Month", "Revenue Budget", "Revenue Actual", "COGS Actual",
                   "Gross Profit", "Opex Actual", "EBITDA Actual", "EBITDA Budget",
                   "EBITDA Margin %"], [12, 16, 16, 16, 16, 16, 16, 16, 15])
    for i, m in enumerate(MONTHS):
        r = i + 2
        ws.cell(row=r, column=1, value=m)
        ws.cell(row=r, column=2, value=sumifs("D", "Revenue", True).format(row=r)).number_format = INR
        ws.cell(row=r, column=3, value=sumifs("E", "Revenue", True).format(row=r)).number_format = INR
        ws.cell(row=r, column=4, value=sumifs("E", "COGS", True).format(row=r)).number_format = INR
        ws.cell(row=r, column=5, value=f"=C{r}-D{r}").number_format = INR
        ws.cell(row=r, column=6, value=sumifs("E", "Opex", True).format(row=r)).number_format = INR
        ws.cell(row=r, column=7, value=f"=E{r}-F{r}").number_format = INR
        ws.cell(row=r, column=8, value=(
            f'=SUMIFS(Raw_Data!$D$2:$D${last},Raw_Data!$C$2:$C${last},"Revenue",Raw_Data!$A$2:$A${last},$A{r})'
            f'-SUMIFS(Raw_Data!$D$2:$D${last},Raw_Data!$C$2:$C${last},"COGS",Raw_Data!$A$2:$A${last},$A{r})'
            f'-SUMIFS(Raw_Data!$D$2:$D${last},Raw_Data!$C$2:$C${last},"Opex",Raw_Data!$A$2:$A${last},$A{r})'
        )).number_format = INR
        ws.cell(row=r, column=9, value=f'=IF(C{r}=0,"",G{r}/C{r})').number_format = PCT
    r = len(MONTHS) + 2
    ws.cell(row=r, column=1, value="TOTAL").font = BOLD
    for c in range(2, 9):
        col = get_column_letter(c)
        ws.cell(row=r, column=c, value=f"=SUM({col}2:{col}{r-1})").number_format = INR
        ws.cell(row=r, column=c).font = BOLD
    ws.cell(row=r, column=9, value=f"=IF(C{r}=0,\"\",G{r}/C{r})").number_format = PCT
    ws.conditional_formatting.add(f"I2:I{r-1}",
        CellIsRule(operator="lessThan", formula=["0"], font=Font(color="C00000", bold=True)))

    ws = wb.create_sheet("By_Category")
    header(ws, 1, ["Category", "Type", "Budget (INR)", "Actual (INR)",
                   "Variance (INR)", "Variance %", "Signal"], [24, 12, 16, 16, 16, 12, 14])
    for i, (cat, typ, *_rest) in enumerate(LINES):
        r = i + 2
        ws.cell(row=r, column=1, value=cat)
        ws.cell(row=r, column=2, value=typ)
        ws.cell(row=r, column=3, value=f'=SUMIF(Raw_Data!$B$2:$B${last},$A{r},Raw_Data!$D$2:$D${last})').number_format = INR
        ws.cell(row=r, column=4, value=f'=SUMIF(Raw_Data!$B$2:$B${last},$A{r},Raw_Data!$E$2:$E${last})').number_format = INR
        ws.cell(row=r, column=5, value=f"=D{r}-C{r}").number_format = INR
        ws.cell(row=r, column=6, value=f'=IF(C{r}=0,"",D{r}/C{r}-1)').number_format = PCT
        ws.cell(row=r, column=7, value=(
            f'=IF(B{r}="Revenue",IF(F{r}>=0,"Favourable","Adverse"),'
            f'IF(F{r}<=0,"Favourable","Adverse"))'))

    ws = wb.create_sheet("Dashboard")
    ws.column_dimensions["A"].width = 34
    ws.column_dimensions["B"].width = 22
    ws.column_dimensions["C"].width = 34
    ws.column_dimensions["D"].width = 22
    ws["A1"] = "Monthly Financial Reporting — 2026 Dashboard (INR)"
    ws["A1"].font = Font(bold=True, size=14)
    tot = len(MONTHS) + 2
    kpis = [
        ("Revenue (actual)", f"=Monthly_PL!C{tot}", INR),
        ("Revenue vs budget", f"=IF(Monthly_PL!B{tot}=0,\"\",Monthly_PL!C{tot}/Monthly_PL!B{tot}-1)", PCT),
        ("Gross margin %", f"=IF(Monthly_PL!C{tot}=0,\"\",Monthly_PL!E{tot}/Monthly_PL!C{tot})", PCT),
        ("EBITDA (actual)", f"=Monthly_PL!G{tot}", INR),
        ("EBITDA vs budget (INR)", f"=Monthly_PL!G{tot}-Monthly_PL!H{tot}", INR),
        ("EBITDA margin %", f"=Monthly_PL!I{tot}", PCT),
        ("Opex (actual)", f"=Monthly_PL!F{tot}", INR),
        ("Best revenue month", f'=INDEX(Monthly_PL!A2:A{tot-1},MATCH(MAX(Monthly_PL!C2:C{tot-1}),Monthly_PL!C2:C{tot-1},0))', None),
    ]
    for i, (label, formula, fmt) in enumerate(kpis):
        r = 3 + i
        ws.cell(row=r, column=1, value=label).font = BOLD
        c = ws.cell(row=r, column=2, value=formula)
        if fmt: c.number_format = fmt
    bar = BarChart(); bar.title = "Monthly Revenue: Budget vs Actual"
    bar.add_data(Reference(wb["Monthly_PL"], min_col=2, max_col=3, min_row=1, max_row=tot - 1), titles_from_data=True)
    bar.set_categories(Reference(wb["Monthly_PL"], min_col=1, min_row=2, max_row=tot - 1))
    ws.add_chart(bar, "A12")
    line = LineChart(); line.title = "Monthly EBITDA: Actual vs Budget"
    line.add_data(Reference(wb["Monthly_PL"], min_col=7, max_col=8, min_row=1, max_row=tot - 1), titles_from_data=True)
    line.set_categories(Reference(wb["Monthly_PL"], min_col=1, min_row=2, max_row=tot - 1))
    ws.add_chart(line, "A28")

    ws = wb.create_sheet("Checks")
    header(ws, 1, ["Check", "Result"], [72, 14])
    checks = [
        ("Raw rows = 120 monthly lines", f'=IF(COUNTA(Raw_Data!A2:A{last})={len(rows)},"PASS","FAIL")'),
        ("Monthly revenue actual ties to raw SUMIF", f'=IF(ROUND(Monthly_PL!C{tot}-SUMIF(Raw_Data!C2:C{last},"Revenue",Raw_Data!E2:E{last}),0)=0,"PASS","FAIL")'),
        ("Category budget ties to raw total", f'=IF(ROUND(SUM(By_Category!C2:C{len(LINES)+1})-SUM(Raw_Data!D2:D{last}),0)=0,"PASS","FAIL")'),
        ("Category actual ties to raw total", f'=IF(ROUND(SUM(By_Category!D2:D{len(LINES)+1})-SUM(Raw_Data!E2:E{last}),0)=0,"PASS","FAIL")'),
        ("Gross profit = revenue - COGS (total)", f'=IF(ROUND(Monthly_PL!E{tot}-(Monthly_PL!C{tot}-Monthly_PL!D{tot}),0)=0,"PASS","FAIL")'),
        ("EBITDA = gross - opex (total)", f'=IF(ROUND(Monthly_PL!G{tot}-(Monthly_PL!E{tot}-Monthly_PL!F{tot}),0)=0,"PASS","FAIL")'),
        ("No blank type on populated rows", f'=IF(COUNTBLANK(Raw_Data!C2:C{len(rows)+1})=0,"PASS","FAIL")'),
    ]
    for i, (label, formula) in enumerate(checks):
        ws.cell(row=i + 2, column=1, value=label)
        ws.cell(row=i + 2, column=2, value=formula).font = BOLD

    out = out or os.path.join(HERE, "budget-vs-actual-reporting.xlsx")
    wb.save(out)
    return out

if __name__ == "__main__":
    rows = make_rows()
    os.makedirs(os.path.join(HERE, "data"), exist_ok=True)
    with open(os.path.join(HERE, "data", "monthly_lines.csv"), "w", newline="") as f:
        w = csv.DictWriter(f, fieldnames=["month", "category", "type", "budget", "actual"])
        w.writeheader(); w.writerows(rows)
    with open(os.path.join(HERE, "data", "ground_truth.json"), "w") as f:
        json.dump(ground_truth(rows), f, indent=2)
    print("built", build())
    print(json.dumps(ground_truth(rows), indent=2))
