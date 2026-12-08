#!/usr/bin/env python3
"""VariancePulse — Excel data-analytics & accounting-support factory.

Built around the Freelancer lead "Excel Data Analytics and Accounting
Support" (ID 40854316): summary reports/charts, trend and variance
analysis, ledger reconciliation, ageing reports, internal-controls checks.

Fictional company: Sharma Traders, Patna (FMCG wholesaler, Apr-Sep 2026).
Deterministic seeded data: re-running the generator reproduces byte-identical
CSV inputs and the same workbook.

    python3 generate.py            # writes data/*.csv + variance-pulse.xlsx

Outputs (genuine OOXML via openpyxl, no pandas):
  Raw_Ledger  dated ledger rows with a formula Month column
  Budget      monthly budget by category
  Summary     monthly income / expense / net with live SUMIFS + variance vs budget
  Variance    budget vs actual by category, live formulas, red/green CF
  Ageing      receivables with formula ageing buckets off an editable as-of date
  Checks      reconciliation / integrity checks (all must read 0)
  Dashboard   5 formula-wired KPIs + 3 native Excel charts
"""

import csv
import random
from datetime import date, timedelta
from pathlib import Path

import openpyxl
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

HERE = Path(__file__).resolve().parent
DATA_DIR = HERE / "data"
XLSX = HERE / "variance-pulse.xlsx"
AS_OF = date(2026, 9, 30)
COMPANY = "Sharma Traders, Patna"
SEED = 42

MONTHS = [(2026, m) for m in range(4, 10)]  # Apr-Sep 2026
MONTH_LABELS = [f"{y}-{m:02d}" for y, m in MONTHS]

EXPENSE_CATS = ["Purchases", "Rent", "Salaries", "Utilities", "Transport", "Misc"]
CUSTOMERS = [
    "Gupta Stores", "Bihar Retail Hub", "Kumkum Mart", "Patna Daily Needs",
    "Shree Traders", "New Anand Bazar", "City Fresh Mart", "Raj Grocery",
    "Maa Tara Stores", "Sunrise Supermarket", "Ganga Retail", "Vikash Traders",
]
PARTIES = ["Cash Sale", "UPI / Bank", "Credit Customer"] + CUSTOMERS

# (category, monthly rows, amount low, amount high)
LEDGER_PLAN = [
    ("Income", "Sales", 15, 8_000, 95_000),
    ("Expense", "Purchases", 12, 5_000, 60_000),
    ("Expense", "Rent", 1, 18_000, 18_000),
    ("Expense", "Salaries", 2, 42_000, 43_000),
    ("Expense", "Utilities", 3, 3_000, 9_000),
    ("Expense", "Transport", 4, 2_000, 12_000),
    ("Expense", "Misc", 3, 500, 5_000),
]

BUDGET_PLAN = {  # monthly budget per category (Income positive, Expense positive)
    "Sales": [420_000, 450_000, 480_000, 500_000, 520_000, 540_000],
    "Purchases": [260_000, 275_000, 290_000, 300_000, 310_000, 320_000],
    "Rent": [18_000] * 6,
    "Salaries": [85_000] * 6,
    "Utilities": [6_000] * 6,
    "Transport": [8_000] * 6,
    "Misc": [4_000] * 6,
}

HDR_FONT = Font(bold=True, color="FFFFFF")
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
TOTAL_FONT = Font(bold=True)
TOTAL_FILL = PatternFill("solid", fgColor="D9E2F3")
RED_FILL = PatternFill("solid", fgColor="FCE4E4")
GREEN_FILL = PatternFill("solid", fgColor="E2EFDA")
THIN = Side(style="thin", color="BFBFBF")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
MONEY = '#,##0.00'
PCT = '0.0%'
DATE_FMT = 'yyyy-mm-dd'


def month_range(y, m):
    first = date(y, m, 1)
    nxt = date(y + 1, 1, 1) if m == 12 else date(y, m + 1, 1)
    return first, nxt - timedelta(days=1)


def build_ledger():
    rng = random.Random(SEED)
    rows = []
    ref = 1000
    for (y, m) in MONTHS:
        first, last = month_range(y, m)
        span = (last - first).days
        for (kind, cat, n, lo, hi) in LEDGER_PLAN:
            for _ in range(n):
                ref += 1
                day = first + timedelta(days=rng.randrange(span + 1))
                rows.append({
                    "date": day.isoformat(),
                    "ref": f"TR-{ref}",
                    "type": kind,
                    "category": cat,
                    "party": rng.choice(PARTIES),
                    "description": f"{cat} — {day.strftime('%b %Y')}",
                    "amount": round(rng.uniform(lo, hi), 2),
                })
    rows.sort(key=lambda r: (r["date"], r["ref"]))
    return rows


def build_budget():
    rows = []
    for (y, m), label in zip(MONTHS, MONTH_LABELS):
        for cat, values in BUDGET_PLAN.items():
            kind = "Income" if cat == "Sales" else "Expense"
            rows.append({
                "month": label, "category": cat, "type": kind,
                "amount": values[MONTHS.index((y, m))],
            })
    return rows


def build_receivables():
    rng = random.Random(SEED + 7)
    rows = []
    for i in range(1, 41):
        inv_date = date(2026, rng.randrange(4, 10), rng.randrange(1, 28))
        due = inv_date + timedelta(days=30)
        amount = round(rng.uniform(10_000, 180_000), 2)
        roll = rng.random()
        received = amount if roll < 0.45 else (round(amount * rng.uniform(0.2, 0.8), 2) if roll < 0.7 else 0.0)
        rows.append({
            "customer": rng.choice(CUSTOMERS),
            "invoice": f"INV-{2400 + i}",
            "invoice_date": inv_date.isoformat(),
            "amount": amount,
            "due_date": due.isoformat(),
            "received": received,
        })
    rows.sort(key=lambda r: (r["due_date"], r["invoice"]))
    return rows


def write_csvs(ledger, budget, receivables):
    DATA_DIR.mkdir(exist_ok=True)
    with open(DATA_DIR / "transactions.csv", "w", newline="") as f:
        w = csv.DictWriter(f, fieldnames=["date", "ref", "type", "category", "party", "description", "amount"])
        w.writeheader()
        w.writerows(ledger)
    with open(DATA_DIR / "budget.csv", "w", newline="") as f:
        w = csv.DictWriter(f, fieldnames=["month", "category", "type", "amount"])
        w.writeheader()
        w.writerows(budget)
    with open(DATA_DIR / "receivables.csv", "w", newline="") as f:
        w = csv.DictWriter(f, fieldnames=["customer", "invoice", "invoice_date", "amount", "due_date", "received"])
        w.writeheader()
        w.writerows(receivables)


def style_header(ws, row, ncols):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = HDR_FONT
        cell.fill = HDR_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = BOX


def build_workbook(ledger, budget, receivables):
    wb = openpyxl.Workbook()
    n_ledger = len(ledger)
    n_budget = len(budget)
    n_recv = len(receivables)
    L = n_ledger + 1  # last ledger data row (header row 1)
    B = n_budget + 1
    R = n_recv + 2    # receivables data ends row R (header row 2, as-of row 1)

    # ---- Raw_Ledger ----
    ws = wb.active
    ws.title = "Raw_Ledger"
    ws.append(["Date", "Ref", "Type", "Category", "Party", "Description", "Amount", "Month"])
    for r in ledger:
        ws.append([date.fromisoformat(r["date"]), r["ref"], r["type"], r["category"],
                   r["party"], r["description"], r["amount"], None])
    for row in range(2, L + 1):
        ws.cell(row=row, column=8).value = f'=TEXT(A{row},"yyyy-mm")'
        ws.cell(row=row, column=1).number_format = DATE_FMT
        ws.cell(row=row, column=7).number_format = MONEY
    style_header(ws, 1, 8)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:H{L}"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    for col, w in zip("ABCDEFGH", [12, 10, 10, 12, 20, 26, 14, 10]):
        ws.column_dimensions[col].width = w

    # ---- Budget ----
    wb2 = wb.create_sheet("Budget")
    wb2.append(["Month", "Category", "Type", "Amount"])
    for r in budget:
        wb2.append([r["month"], r["category"], r["type"], r["amount"]])
    for row in range(2, B + 1):
        wb2.cell(row=row, column=4).number_format = MONEY
    style_header(wb2, 1, 4)
    wb2.freeze_panes = "A2"
    wb2.auto_filter.ref = f"A1:D{B}"
    for col, w in zip("ABCD", [10, 12, 10, 16]):
        wb2.column_dimensions[col].width = w

    # ---- Summary (monthly, live SUMIFS) ----
    sm = wb.create_sheet("Summary")
    sm.append(["Month", "Income", "Expense", "Net", "Budget Income",
               "Budget Expense", "Budget Net", "Variance", "Variance %"])
    for i, label in enumerate(MONTH_LABELS):
        r = i + 2
        sm.cell(row=r, column=1).value = label
        sm.cell(row=r, column=2).value = (
            f'=SUMIFS(Raw_Ledger!$G$2:$G${L},Raw_Ledger!$H$2:$H${L},$A{r},'
            f'Raw_Ledger!$C$2:$C${L},"Income")')
        sm.cell(row=r, column=3).value = (
            f'=SUMIFS(Raw_Ledger!$G$2:$G${L},Raw_Ledger!$H$2:$H${L},$A{r},'
            f'Raw_Ledger!$C$2:$C${L},"Expense")')
        sm.cell(row=r, column=4).value = f"=B{r}-C{r}"
        sm.cell(row=r, column=5).value = (
            f'=SUMIFS(Budget!$D$2:$D${B},Budget!$A$2:$A${B},$A{r},'
            f'Budget!$C$2:$C${B},"Income")')
        sm.cell(row=r, column=6).value = (
            f'=SUMIFS(Budget!$D$2:$D${B},Budget!$A$2:$A${B},$A{r},'
            f'Budget!$C$2:$C${B},"Expense")')
        sm.cell(row=r, column=7).value = f"=E{r}-F{r}"
        sm.cell(row=r, column=8).value = f"=D{r}-G{r}"
        sm.cell(row=r, column=9).value = f"=IF(G{r}=0,0,H{r}/G{r})"
    tr = len(MONTH_LABELS) + 2  # TOTAL row
    sm.cell(row=tr, column=1).value = "TOTAL"
    for c in range(2, 9):
        col = openpyxl.utils.get_column_letter(c)
        sm.cell(row=tr, column=c).value = f"=SUM({col}2:{col}{tr - 1})"
    sm.cell(row=tr, column=9).value = f"=IF(G{tr}=0,0,H{tr}/G{tr})"
    for row in range(2, tr + 1):
        for c in range(2, 9):
            sm.cell(row=row, column=c).number_format = MONEY
        sm.cell(row=row, column=9).number_format = PCT
    for c in range(1, 10):
        cell = sm.cell(row=tr, column=c)
        cell.font = TOTAL_FONT
        cell.fill = TOTAL_FILL
    style_header(sm, 1, 9)
    sm.column_dimensions["A"].width = 10
    for col in "BCDEFGH":
        sm.column_dimensions[col].width = 16
    sm.column_dimensions["I"].width = 12
    sm.conditional_formatting.add(f"H2:H{tr}",
        CellIsRule(operator="lessThan", formula=["0"], fill=RED_FILL))
    sm.conditional_formatting.add(f"H2:H{tr}",
        CellIsRule(operator="greaterThan", formula=["0"], fill=GREEN_FILL))

    # ---- Variance (by category) ----
    va = wb.create_sheet("Variance")
    va.append(["Category", "Budget", "Actual", "Variance", "Variance %"])
    cats = ["Sales"] + EXPENSE_CATS
    for i, cat in enumerate(cats):
        r = i + 2
        va.cell(row=r, column=1).value = cat
        va.cell(row=r, column=2).value = (
            f'=SUMIFS(Budget!$D$2:$D${B},Budget!$B$2:$B${B},$A{r})')
        va.cell(row=r, column=3).value = (
            f'=SUMIFS(Raw_Ledger!$G$2:$G${L},Raw_Ledger!$D$2:$D${L},$A{r})')
        va.cell(row=r, column=4).value = f"=C{r}-B{r}"
        va.cell(row=r, column=5).value = f"=IF(B{r}=0,0,D{r}/B{r})"
    vtr = len(cats) + 2
    va.cell(row=vtr, column=1).value = "TOTAL"
    for c in range(2, 5):
        col = openpyxl.utils.get_column_letter(c)
        va.cell(row=vtr, column=c).value = f"=SUM({col}2:{col}{vtr - 1})"
    va.cell(row=vtr, column=5).value = f"=IF(B{vtr}=0,0,D{vtr}/B{vtr})"
    for row in range(2, vtr + 1):
        for c in range(2, 5):
            va.cell(row=row, column=c).number_format = MONEY
        va.cell(row=row, column=5).number_format = PCT
    for c in range(1, 6):
        cell = va.cell(row=vtr, column=c)
        cell.font = TOTAL_FONT
        cell.fill = TOTAL_FILL
    style_header(va, 1, 5)
    for col, w in zip("ABCDE", [12, 16, 16, 16, 12]):
        va.column_dimensions[col].width = w
    va.conditional_formatting.add(f"D2:D{vtr}",
        CellIsRule(operator="lessThan", formula=["0"], fill=RED_FILL))
    va.conditional_formatting.add(f"D2:D{vtr}",
        CellIsRule(operator="greaterThan", formula=["0"], fill=GREEN_FILL))

    # ---- Ageing ----
    ag = wb.create_sheet("Ageing")
    ag["A1"] = "As-of date:"
    ag["A1"].font = Font(bold=True)
    ag["B1"] = AS_OF
    ag["B1"].number_format = DATE_FMT
    ag["B1"].font = Font(bold=True)
    ag.append(["Customer", "Invoice", "Invoice Date", "Amount", "Due Date",
               "Received", "Outstanding", "Bucket"])
    for i, r in enumerate(receivables):
        row = i + 3
        ag.cell(row=row, column=1).value = r["customer"]
        ag.cell(row=row, column=2).value = r["invoice"]
        ag.cell(row=row, column=3).value = date.fromisoformat(r["invoice_date"])
        ag.cell(row=row, column=4).value = r["amount"]
        ag.cell(row=row, column=5).value = date.fromisoformat(r["due_date"])
        ag.cell(row=row, column=6).value = r["received"]
        ag.cell(row=row, column=7).value = f"=D{row}-F{row}"
        ag.cell(row=row, column=8).value = (
            f'=IF(G{row}<=0,"Settled",IF($B$1-E{row}<=0,"Current",'
            f'IF($B$1-E{row}<=30,"1-30",IF($B$1-E{row}<=60,"31-60",'
            f'IF($B$1-E{row}<=90,"61-90","90+")))))')
        for c in (3, 5):
            ag.cell(row=row, column=c).number_format = DATE_FMT
        for c in (4, 6, 7):
            ag.cell(row=row, column=c).number_format = MONEY
    style_header(ag, 2, 8)
    ag.freeze_panes = "A3"
    ag.auto_filter.ref = f"A2:H{R}"
    for col, w in zip("ABCDEFGH", [20, 10, 13, 14, 13, 14, 14, 10]):
        ag.column_dimensions[col].width = w
    # bucket summary in J:K
    ag["J2"] = "Bucket"
    ag["K2"] = "Outstanding"
    style_header(ag, 2, 11)  # styles J2:K2 via loop below (only J,K touched)
    for c in range(1, 10):
        ag.cell(row=2, column=c).font = HDR_FONT
        ag.cell(row=2, column=c).fill = HDR_FILL
    ag["J2"].font = HDR_FONT
    ag["J2"].fill = HDR_FILL
    ag["K2"].font = HDR_FONT
    ag["K2"].fill = HDR_FILL
    buckets = ["Current", "1-30", "31-60", "61-90", "90+", "Settled"]
    for i, b in enumerate(buckets):
        r = i + 3
        ag.cell(row=r, column=10).value = b
        ag.cell(row=r, column=11).value = (
            f'=SUMIFS($G$3:$G${R},$H$3:$H${R},$J{r})')
        ag.cell(row=r, column=11).number_format = MONEY
    tr2 = len(buckets) + 3
    ag.cell(row=tr2, column=10).value = "TOTAL"
    ag.cell(row=tr2, column=11).value = f"=SUM(K3:K{tr2 - 1})"
    ag.cell(row=tr2, column=11).number_format = MONEY
    for c in (10, 11):
        cell = ag.cell(row=tr2, column=c)
        cell.font = TOTAL_FONT
        cell.fill = TOTAL_FILL
    ag.column_dimensions["J"].width = 10
    ag.column_dimensions["K"].width = 16
    ag.conditional_formatting.add(f"H3:H{R}",
        CellIsRule(operator="equal", formula=['"90+"'], fill=RED_FILL))

    # ---- Checks ----
    ck = wb.create_sheet("Checks")
    ck.append(["Check", "Computed", "Expected", "Difference", "Status"])
    checks = [
        ("Ledger rows", f"=COUNTA(Raw_Ledger!A2:A{L})", n_ledger),
        ("Ledger income total", f'=SUMIFS(Raw_Ledger!$G$2:$G${L},Raw_Ledger!$C$2:$C${L},"Income")',
         f"=Summary!B{tr}"),
        ("Ledger expense total", f'=SUMIFS(Raw_Ledger!$G$2:$G${L},Raw_Ledger!$C$2:$C${L},"Expense")',
         f"=Summary!C{tr}"),
        ("Ageing outstanding total", f"=SUM(Ageing!G3:G{R})", f"=Ageing!K{tr2}"),
        ("Budget total", f"=SUM(Budget!D2:D{B})", f"=Summary!E{tr}+Summary!F{tr}"),
        ("Blank categories in ledger", f"=COUNTBLANK(Raw_Ledger!D2:D{L})", 0),
    ]
    for i, (name, formula, expected) in enumerate(checks):
        r = i + 2
        ck.cell(row=r, column=1).value = name
        ck.cell(row=r, column=2).value = formula
        ck.cell(row=r, column=3).value = expected
        ck.cell(row=r, column=4).value = f"=B{r}-C{r}"
        ck.cell(row=r, column=5).value = f'=IF(ABS(D{r})<0.01,"OK","FAIL")'
        for c in (2, 3, 4):
            ck.cell(row=r, column=c).number_format = MONEY
    style_header(ck, 1, 5)
    ck.column_dimensions["A"].width = 28
    for col in "BCD":
        ck.column_dimensions[col].width = 18
    ck.column_dimensions["E"].width = 10
    ck.conditional_formatting.add(f"E2:E{len(checks) + 1}",
        CellIsRule(operator="equal", formula=['"FAIL"'], fill=RED_FILL))

    # ---- Dashboard ----
    db = wb.create_sheet("Dashboard")
    db["A1"] = f"{COMPANY} — Analytics Dashboard (Apr–Sep 2026)"
    db["A1"].font = Font(bold=True, size=14)
    kpis = [
        ("Total Income", f"=Summary!B{tr}"),
        ("Total Expense", f"=Summary!C{tr}"),
        ("Net (Apr–Sep)", f"=Summary!D{tr}"),
        ("Net vs Budget", f"=Summary!H{tr}"),
        ("Overdue 90+ days", "=Ageing!K7"),  # buckets rows 3-8; "90+" is row 7
    ]
    for i, (label, formula) in enumerate(kpis):
        r = 3 + i
        db.cell(row=r, column=1).value = label
        db.cell(row=r, column=1).font = Font(bold=True)
        db.cell(row=r, column=2).value = formula
        db.cell(row=r, column=2).number_format = MONEY
        db.cell(row=r, column=2).font = Font(bold=True, size=12)
    db.column_dimensions["A"].width = 22
    db.column_dimensions["B"].width = 20

    bar = BarChart()
    bar.type = "col"
    bar.title = "Monthly Net (Income - Expense)"
    bar.y_axis.title = "INR"
    bar.add_data(Reference(sm, min_col=4, min_row=1, max_row=tr - 1), titles_from_data=True)
    bar.set_categories(Reference(sm, min_col=1, min_row=2, max_row=tr - 1))
    bar.shape = 4
    db.add_chart(bar, "A9")

    line = LineChart()
    line.title = "Actual Net vs Budget Net"
    line.y_axis.title = "INR"
    line.add_data(Reference(sm, min_col=4, min_row=1, max_row=tr - 1), titles_from_data=True)
    line.add_data(Reference(sm, min_col=7, min_row=1, max_row=tr - 1), titles_from_data=True)
    line.set_categories(Reference(sm, min_col=1, min_row=2, max_row=tr - 1))
    db.add_chart(line, "A24")

    pie = PieChart()
    pie.title = "Receivables by Ageing Bucket"
    labels = Reference(ag, min_col=10, min_row=3, max_row=2 + len(buckets))
    data = Reference(ag, min_col=11, min_row=2, max_row=2 + len(buckets))
    pie.add_data(data, titles_from_data=True)
    pie.set_categories(labels)
    db.add_chart(pie, "A39")

    wb.active = wb["Dashboard"]
    wb.save(XLSX)
    return {"ledger_rows": n_ledger, "budget_rows": n_budget,
            "receivable_rows": n_recv, "total_row": tr}


def main():
    ledger = build_ledger()
    budget = build_budget()
    receivables = build_receivables()
    write_csvs(ledger, budget, receivables)
    info = build_workbook(ledger, budget, receivables)
    print(f"ledger rows: {info['ledger_rows']}, budget rows: {info['budget_rows']}, "
          f"receivables: {info['receivable_rows']}")
    print(f"wrote {XLSX} and {DATA_DIR}/{{transactions,budget,receivables}}.csv")


if __name__ == "__main__":
    main()
