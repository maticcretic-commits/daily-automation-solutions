#!/usr/bin/env python3
"""Build finance-mis-dashboard.xlsx for FinanceMISForge.

Reads data/daily_sales.csv + data/daily_expenses.csv +
data/daily_collections.csv and writes a genuine formula-driven workbook
that auto-generates an MIS from daily dumps — the shape of the
"Automated Finance MIS Dashboard" brief (Freelancer ID 40855798):

  Guide           — walkthrough: what this is, how to refresh it, sheet map
  Raw_Sales       — daily sales dump + live derived columns (Collected via
                    SUMIF on Raw_Collections, Outstanding, Month, Days
                    Overdue vs the editable as-of date, Ageing Bucket)
                    + TOTAL row
  Raw_Expenses    — daily expense dump + live Month column + TOTAL row
  Raw_Collections — daily receipts dump + live Month column + TOTAL row
  Monthly_PnL     — SUMIFS by month: Sales, COGS, Gross Profit, Expenses,
                    Collections, Net Profit, GP/Net margin + TOTAL row
  Branch          — SUMIFS by branch: Sales, COGS, Gross Profit, Expenses,
                    Net Profit, Margin, Collections, Collection Efficiency
                    + TOTAL row
  Ageing          — editable as-of date (B2) + SUMIFS/COUNTIFS bucket
                    summary (Current / 1-30 / 31-60 / 61-90 / 90+ / Settled)
                    + TOTAL row
  Cashflow        — monthly Cash In (collections) vs Cash Out (expenses),
                    Net Cash, running Cumulative + TOTAL row
  Checks          — 8 integrity checks vs the Python ground truth
  Dashboard       — focus-month dropdown driving 6 KPIs + monthly table
                    + 3 native charts

Every computed figure is a live A1-style formula (no hard-coded results,
no Table objects, no structured references). SUMIFS ranges use full column
letters on both ends with headroom past the data so pasted daily dumps
keep working. TOTAL rows carry no Month/Branch/Bucket value, so they are
never double-counted by the SUMIFS.
"""
import csv
import datetime as dt
import json
import os

from openpyxl import Workbook
from openpyxl.chart import BarChart, PieChart, Reference
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

BASE = os.path.dirname(os.path.abspath(__file__))
DATA = os.path.join(BASE, "data")
OUT = os.path.join(BASE, "finance-mis-dashboard.xlsx")

MONTHS = ["2026-04", "2026-05", "2026-06",
          "2026-07", "2026-08", "2026-09"]
BRANCHES = ["Gaya", "Muzaffarpur", "Patna"]
BUCKETS = ["Current", "1-30", "31-60", "61-90", "90+", "Settled"]
FOCUS = "2026-09"
AS_OF = dt.date(2026, 9, 30)
HEADROOM = 2000  # SUMIFS ranges extend past the data for pasted rows

MONEY = "\u20b9#,##0.00"
COUNT = "#,##0"
PCT = "0.00%"
TITLE_FONT = Font(bold=True, size=14)
HEAD_FONT = Font(bold=True, color="FFFFFF")
HEAD_FILL = PatternFill("solid", fgColor="1F4E79")
TOTAL_FONT = Font(bold=True)
TOTAL_FILL = PatternFill("solid", fgColor="D9E2F3")
RED_FILL = PatternFill("solid", fgColor="FFC7CE")
GREEN_FILL = PatternFill("solid", fgColor="C6EFCE")


def style_header(ws, row, ncols):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = HEAD_FONT
        cell.fill = HEAD_FILL
        cell.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.row_dimensions[row].height = 30


def style_total(ws, row, ncols):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = TOTAL_FONT
        cell.fill = TOTAL_FILL


def load_csv(name):
    with open(os.path.join(DATA, name), newline="") as f:
        return list(csv.DictReader(f))


def build():
    sales = load_csv("daily_sales.csv")
    expenses = load_csv("daily_expenses.csv")
    collections = load_csv("daily_collections.csv")
    with open(os.path.join(DATA, "ground_truth.json")) as f:
        gt = json.load(f)

    wb = Workbook()

    # ---------------------------------------------------------------- Guide
    ws = wb.active
    ws.title = "Guide"
    ws["A1"] = "FinanceMISForge — Automated Finance MIS Dashboard"
    ws["A1"].font = TITLE_FONT
    lines = [
        "Demo built around the 'Automated Finance MIS Dashboard' brief:",
        "Excel MIS dashboards that auto-generate from daily data dumps —",
        "monthly P&L, branch-wise profitability, expenses, ageing and cash",
        "flow, with live dashboards, charts, KPIs and automated refresh.",
        "",
        "Company (fictional): Khandelwal Trading Co., Patna — FMCG",
        "wholesaler, 3 branches (Patna, Muzaffarpur, Gaya), Apr–Sep 2026.",
        "All data is seeded and invented; nothing here is a real client.",
        "",
        "HOW TO REFRESH (the automated part):",
        "1. Paste each day's new dump rows at the bottom of Raw_Sales,",
        "   Raw_Expenses and Raw_Collections (above the TOTAL row).",
        "2. Copy the formula columns down (Collected, Outstanding,",
        "   Month, Days Overdue, Ageing Bucket on Raw_Sales; Month on",
        "   the other two). The SUMIFS ranges already run to row 2000.",
        "3. Monthly_PnL, Branch, Ageing, Cashflow and the Dashboard",
        "   update themselves. Change the as-of date on Ageing!B2 to",
        "   re-age every outstanding invoice at once.",
        "",
        "SHEET MAP:",
        "Raw_Sales / Raw_Expenses / Raw_Collections — daily dumps.",
        "Monthly_PnL — month-wise P&L with margins.",
        "Branch — branch-wise profitability + collection efficiency.",
        "Ageing — outstanding by ageing bucket off the as-of date.",
        "Cashflow — monthly cash in vs cash out, running cumulative.",
        "Checks — 8 integrity checks vs the independent Python totals.",
        "Dashboard — focus-month KPIs + charts (pick the month in B3).",
    ]
    for i, line in enumerate(lines, start=3):
        ws.cell(row=i, column=1, value=line)
    ws.column_dimensions["A"].width = 78

    # ------------------------------------------------------------ Raw_Sales
    ws = wb.create_sheet("Raw_Sales")
    headers = ["Date", "Branch", "Category", "Invoice", "Customer",
               "Amount", "Cost", "Status", "Due Date", "Collected",
               "Outstanding", "Month", "Days Overdue", "Ageing Bucket"]
    ws.append(headers)
    style_header(ws, 1, len(headers))
    for i, s in enumerate(sales, start=2):
        ws.cell(row=i, column=1,
               value=dt.date.fromisoformat(s["date"])).number_format = "yyyy-mm-dd"
        ws.cell(row=i, column=2, value=s["branch"])
        ws.cell(row=i, column=3, value=s["category"])
        ws.cell(row=i, column=4, value=s["invoice"])
        ws.cell(row=i, column=5, value=s["customer"])
        ws.cell(row=i, column=6, value=float(s["amount"])).number_format = MONEY
        ws.cell(row=i, column=7, value=float(s["cost"])).number_format = MONEY
        ws.cell(row=i, column=8, value=s["status"])
        ws.cell(row=i, column=9,
               value=dt.date.fromisoformat(s["due_date"])).number_format = "yyyy-mm-dd"
        # Collected: what Raw_Collections says was received for this invoice.
        ws.cell(row=i, column=10, value=(
            f"=SUMIF(Raw_Collections!$C$2:$C${HEADROOM},$D{i},"
            f"Raw_Collections!$E$2:$E${HEADROOM})")).number_format = MONEY
        ws.cell(row=i, column=11, value=f"=F{i}-J{i}").number_format = MONEY
        ws.cell(row=i, column=12, value=f'=TEXT(A{i},"yyyy-mm")')
        ws.cell(row=i, column=13, value=(
            f'=IF(H{i}="Paid",0,MAX(0,Ageing!$B$2-I{i}))'))
        ws.cell(row=i, column=14, value=(
            f'=IF(H{i}="Paid","Settled",IF(M{i}=0,"Current",'
            f'IF(M{i}<=30,"1-30",IF(M{i}<=60,"31-60",'
            f'IF(M{i}<=90,"61-90","90+")))))'))
    n = len(sales)
    tr = n + 2
    ws.cell(row=tr, column=1, value="TOTAL")
    for col, letter in ((6, "F"), (7, "G"), (10, "J"), (11, "K")):
        ws.cell(row=tr, column=col,
               value=f"=SUM({letter}2:{letter}{n + 1})").number_format = MONEY
    style_total(ws, tr, len(headers))
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:N{n + 1}"
    widths = [12, 13, 12, 11, 18, 13, 13, 9, 12, 13, 13, 9, 13, 13]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[ws.cell(row=1, column=i).column_letter].width = w
    ws.conditional_formatting.add(
        f"K2:K{n + 1}",
        CellIsRule(operator="greaterThan", formula=["0"], fill=RED_FILL))

    # --------------------------------------------------------- Raw_Expenses
    ws = wb.create_sheet("Raw_Expenses")
    headers = ["Date", "Branch", "Category", "Amount", "Month"]
    ws.append(headers)
    style_header(ws, 1, len(headers))
    for i, e in enumerate(expenses, start=2):
        ws.cell(row=i, column=1,
               value=dt.date.fromisoformat(e["date"])).number_format = "yyyy-mm-dd"
        ws.cell(row=i, column=2, value=e["branch"])
        ws.cell(row=i, column=3, value=e["category"])
        ws.cell(row=i, column=4, value=float(e["amount"])).number_format = MONEY
        ws.cell(row=i, column=5, value=f'=TEXT(A{i},"yyyy-mm")')
    n_e = len(expenses)
    tr = n_e + 2
    ws.cell(row=tr, column=1, value="TOTAL")
    ws.cell(row=tr, column=4,
           value=f"=SUM(D2:D{n_e + 1})").number_format = MONEY
    style_total(ws, tr, len(headers))
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:E{n_e + 1}"
    for i, w in enumerate([12, 13, 12, 13, 9], start=1):
        ws.column_dimensions[ws.cell(row=1, column=i).column_letter].width = w

    # ------------------------------------------------------- Raw_Collections
    ws = wb.create_sheet("Raw_Collections")
    headers = ["Date", "Branch", "Invoice", "Customer", "Amount", "Month"]
    ws.append(headers)
    style_header(ws, 1, len(headers))
    for i, c in enumerate(collections, start=2):
        ws.cell(row=i, column=1,
               value=dt.date.fromisoformat(c["date"])).number_format = "yyyy-mm-dd"
        ws.cell(row=i, column=2, value=c["branch"])
        ws.cell(row=i, column=3, value=c["invoice"])
        ws.cell(row=i, column=4, value=c["customer"])
        ws.cell(row=i, column=5, value=float(c["amount"])).number_format = MONEY
        ws.cell(row=i, column=6, value=f'=TEXT(A{i},"yyyy-mm")')
    n_c = len(collections)
    tr = n_c + 2
    ws.cell(row=tr, column=1, value="TOTAL")
    ws.cell(row=tr, column=5,
           value=f"=SUM(E2:E{n_c + 1})").number_format = MONEY
    style_total(ws, tr, len(headers))
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:F{n_c + 1}"
    for i, w in enumerate([12, 13, 11, 18, 13, 9], start=1):
        ws.column_dimensions[ws.cell(row=1, column=i).column_letter].width = w

    # ----------------------------------------------------------- Monthly_PnL
    ws = wb.create_sheet("Monthly_PnL")
    headers = ["Month", "Sales", "COGS", "Gross Profit", "Expenses",
               "Collections", "Net Profit", "GP Margin", "Net Margin"]
    ws.append(["Monthly P&L — Khandelwal Trading Co. (Apr–Sep 2026)"])
    ws["A1"].font = TITLE_FONT
    ws.append([])
    ws.append(headers)
    style_header(ws, 3, len(headers))
    for i, m in enumerate(MONTHS, start=4):
        r = i
        ws.cell(row=r, column=1, value=m)
        ws.cell(row=r, column=2, value=(
            f"=SUMIFS(Raw_Sales!$F$2:$F${HEADROOM},"
            f"Raw_Sales!$L$2:$L${HEADROOM},$A{r})")).number_format = MONEY
        ws.cell(row=r, column=3, value=(
            f"=SUMIFS(Raw_Sales!$G$2:$G${HEADROOM},"
            f"Raw_Sales!$L$2:$L${HEADROOM},$A{r})")).number_format = MONEY
        ws.cell(row=r, column=4, value=f"=B{r}-C{r}").number_format = MONEY
        ws.cell(row=r, column=5, value=(
            f"=SUMIFS(Raw_Expenses!$D$2:$D${HEADROOM},"
            f"Raw_Expenses!$E$2:$E${HEADROOM},$A{r})")).number_format = MONEY
        ws.cell(row=r, column=6, value=(
            f"=SUMIFS(Raw_Collections!$E$2:$E${HEADROOM},"
            f"Raw_Collections!$F$2:$F${HEADROOM},$A{r})")).number_format = MONEY
        ws.cell(row=r, column=7, value=f"=D{r}-E{r}").number_format = MONEY
        ws.cell(row=r, column=8, value=f"=IF(B{r}=0,0,D{r}/B{r})").number_format = PCT
        ws.cell(row=r, column=9, value=f"=IF(B{r}=0,0,G{r}/B{r})").number_format = PCT
    tr = 10
    ws.cell(row=tr, column=1, value="TOTAL")
    for col, letter in ((2, "B"), (3, "C"), (4, "D"), (5, "E"),
                        (6, "F"), (7, "G")):
        ws.cell(row=tr, column=col,
               value=f"=SUM({letter}4:{letter}9)").number_format = MONEY
    ws.cell(row=tr, column=8, value=f"=IF(B{tr}=0,0,D{tr}/B{tr})").number_format = PCT
    ws.cell(row=tr, column=9, value=f"=IF(B{tr}=0,0,G{tr}/B{tr})").number_format = PCT
    style_total(ws, tr, len(headers))
    ws.freeze_panes = "A4"
    for i, w in enumerate([10, 15, 15, 15, 15, 15, 15, 11, 11], start=1):
        ws.column_dimensions[ws.cell(row=3, column=i).column_letter].width = w

    # ---------------------------------------------------------------- Branch
    ws = wb.create_sheet("Branch")
    headers = ["Branch", "Sales", "COGS", "Gross Profit", "Expenses",
               "Net Profit", "Net Margin", "Collections",
               "Collection Efficiency"]
    ws.append(["Branch-wise profitability — Apr–Sep 2026"])
    ws["A1"].font = TITLE_FONT
    ws.append([])
    ws.append(headers)
    style_header(ws, 3, len(headers))
    for i, b in enumerate(BRANCHES, start=4):
        r = i
        ws.cell(row=r, column=1, value=b)
        ws.cell(row=r, column=2, value=(
            f"=SUMIFS(Raw_Sales!$F$2:$F${HEADROOM},"
            f"Raw_Sales!$B$2:$B${HEADROOM},$A{r})")).number_format = MONEY
        ws.cell(row=r, column=3, value=(
            f"=SUMIFS(Raw_Sales!$G$2:$G${HEADROOM},"
            f"Raw_Sales!$B$2:$B${HEADROOM},$A{r})")).number_format = MONEY
        ws.cell(row=r, column=4, value=f"=B{r}-C{r}").number_format = MONEY
        ws.cell(row=r, column=5, value=(
            f"=SUMIFS(Raw_Expenses!$D$2:$D${HEADROOM},"
            f"Raw_Expenses!$B$2:$B${HEADROOM},$A{r})")).number_format = MONEY
        ws.cell(row=r, column=6, value=f"=D{r}-E{r}").number_format = MONEY
        ws.cell(row=r, column=7, value=f"=IF(B{r}=0,0,F{r}/B{r})").number_format = PCT
        ws.cell(row=r, column=8, value=(
            f"=SUMIFS(Raw_Collections!$E$2:$E${HEADROOM},"
            f"Raw_Collections!$B$2:$B${HEADROOM},$A{r})")).number_format = MONEY
        ws.cell(row=r, column=9, value=f"=IF(B{r}=0,0,H{r}/B{r})").number_format = PCT
    tr = 7
    ws.cell(row=tr, column=1, value="TOTAL")
    for col, letter in ((2, "B"), (3, "C"), (4, "D"), (5, "E"),
                        (6, "F"), (8, "H")):
        ws.cell(row=tr, column=col,
               value=f"=SUM({letter}4:{letter}6)").number_format = MONEY
    ws.cell(row=tr, column=7, value=f"=IF(B{tr}=0,0,F{tr}/B{tr})").number_format = PCT
    ws.cell(row=tr, column=9, value=f"=IF(B{tr}=0,0,H{tr}/B{tr})").number_format = PCT
    style_total(ws, tr, len(headers))
    ws.freeze_panes = "A4"
    for i, w in enumerate([13, 15, 15, 15, 15, 15, 11, 15, 19], start=1):
        ws.column_dimensions[ws.cell(row=3, column=i).column_letter].width = w

    # ---------------------------------------------------------------- Ageing
    ws = wb.create_sheet("Ageing")
    ws["A1"] = "Ageing of outstanding invoices"
    ws["A1"].font = TITLE_FONT
    ws["A2"] = "As-of date (edit me — every bucket re-ages at once):"
    ws["B2"] = AS_OF
    ws["B2"].number_format = "yyyy-mm-dd"
    ws["B2"].font = Font(bold=True)
    headers = ["Bucket", "Outstanding", "Invoices", "Share of Outstanding"]
    ws.append([])
    ws.append(headers)
    style_header(ws, 4, len(headers))
    for i, b in enumerate(BUCKETS, start=5):
        r = i
        ws.cell(row=r, column=1, value=b)
        ws.cell(row=r, column=2, value=(
            f"=SUMIFS(Raw_Sales!$K$2:$K${HEADROOM},"
            f"Raw_Sales!$N$2:$N${HEADROOM},$A{r})")).number_format = MONEY
        ws.cell(row=r, column=3, value=(
            f"=COUNTIFS(Raw_Sales!$N$2:$N${HEADROOM},$A{r})")).number_format = COUNT
        ws.cell(row=r, column=4,
               value=f"=IF($B$11=0,0,B{r}/$B$11)").number_format = PCT
    tr = 11
    ws.cell(row=tr, column=1, value="TOTAL")
    ws.cell(row=tr, column=2, value="=SUM(B5:B10)").number_format = MONEY
    ws.cell(row=tr, column=3, value="=SUM(C5:C10)").number_format = COUNT
    ws.cell(row=tr, column=4, value="=SUM(D5:D10)").number_format = PCT
    style_total(ws, tr, len(headers))
    ws.column_dimensions["A"].width = 12
    ws.column_dimensions["B"].width = 16
    ws.column_dimensions["C"].width = 11
    ws.column_dimensions["D"].width = 21
    ws.conditional_formatting.add(
        "B5:B10",
        CellIsRule(operator="greaterThan", formula=["0"], fill=RED_FILL))

    # -------------------------------------------------------------- Cashflow
    ws = wb.create_sheet("Cashflow")
    headers = ["Month", "Cash In (Collections)", "Cash Out (Expenses)",
               "Net Cash", "Cumulative Cash"]
    ws.append(["Monthly cash flow — Apr–Sep 2026"])
    ws["A1"].font = TITLE_FONT
    ws.append([])
    ws.append(headers)
    style_header(ws, 3, len(headers))
    for i, m in enumerate(MONTHS, start=4):
        r = i
        ws.cell(row=r, column=1, value=m)
        ws.cell(row=r, column=2, value=(
            f"=SUMIFS(Raw_Collections!$E$2:$E${HEADROOM},"
            f"Raw_Collections!$F$2:$F${HEADROOM},$A{r})")).number_format = MONEY
        ws.cell(row=r, column=3, value=(
            f"=SUMIFS(Raw_Expenses!$D$2:$D${HEADROOM},"
            f"Raw_Expenses!$E$2:$E${HEADROOM},$A{r})")).number_format = MONEY
        ws.cell(row=r, column=4, value=f"=B{r}-C{r}").number_format = MONEY
        if r == 4:
            ws.cell(row=r, column=5, value=f"=D{r}").number_format = MONEY
        else:
            ws.cell(row=r, column=5, value=f"=E{r - 1}+D{r}").number_format = MONEY
    tr = 10
    ws.cell(row=tr, column=1, value="TOTAL")
    for col, letter in ((2, "B"), (3, "C"), (4, "D")):
        ws.cell(row=tr, column=col,
               value=f"=SUM({letter}4:{letter}9)").number_format = MONEY
    ws.cell(row=tr, column=5, value="=E9").number_format = MONEY
    style_total(ws, tr, len(headers))
    ws.freeze_panes = "A4"
    for i, w in enumerate([10, 21, 21, 15, 17], start=1):
        ws.column_dimensions[ws.cell(row=3, column=i).column_letter].width = w

    # ---------------------------------------------------------------- Checks
    ws = wb.create_sheet("Checks")
    ws["A1"] = "Integrity checks — workbook vs independent Python totals"
    ws["A1"].font = TITLE_FONT
    ws.append([])
    headers = ["Check", "Expected (Python)", "Actual (Workbook)", "Result"]
    ws.append(headers)
    style_header(ws, 3, len(headers))
    sales_total_row = len(sales) + 2
    exp_total_row = len(expenses) + 2
    coll_total_row = len(collections) + 2
    checks = [
        ("Sales rows", gt["rows"]["sales"],
         f"=COUNTA(Raw_Sales!$D$2:$D${HEADROOM})", COUNT),
        ("Total sales", gt["totals"]["sales"],
         f"=Raw_Sales!F{sales_total_row}", MONEY),
        ("Total COGS", gt["totals"]["cogs"],
         f"=Raw_Sales!G{sales_total_row}", MONEY),
        ("Total expenses", gt["totals"]["expenses"],
         f"=Raw_Expenses!D{exp_total_row}", MONEY),
        ("Total collections", gt["totals"]["collections"],
         f"=Raw_Collections!E{coll_total_row}", MONEY),
        ("Monthly P&L sales tie-out", gt["totals"]["sales"],
         "=Monthly_PnL!B10", MONEY),
        ("Branch sales tie-out", gt["totals"]["sales"],
         "=Branch!B7", MONEY),
        ("Ageing outstanding tie-out", gt["totals"]["outstanding"],
         "=Ageing!B11", MONEY),
        ("Cashflow net tie-out", round(
            gt["totals"]["collections"] - gt["totals"]["expenses"], 2),
         "=Cashflow!D10", MONEY),
        ("Outstanding = sales − collections", gt["totals"]["outstanding"],
         f"=Raw_Sales!K{sales_total_row}", MONEY),
    ]
    for i, (label, expected, formula, fmt) in enumerate(checks, start=4):
        ws.cell(row=i, column=1, value=label)
        ws.cell(row=i, column=2, value=expected).number_format = fmt
        ws.cell(row=i, column=3, value=formula).number_format = fmt
        ws.cell(row=i, column=4,
               value=f'=IF(ABS(B{i}-C{i})<0.01,"PASS","FAIL")')
    ws.column_dimensions["A"].width = 36
    ws.column_dimensions["B"].width = 20
    ws.column_dimensions["C"].width = 20
    ws.column_dimensions["D"].width = 10
    ws.conditional_formatting.add(
        f"D4:D{3 + len(checks)}",
        CellIsRule(operator="equal", formula=['"FAIL"'], fill=RED_FILL))
    ws.conditional_formatting.add(
        f"D4:D{3 + len(checks)}",
        CellIsRule(operator="equal", formula=['"PASS"'], fill=GREEN_FILL))

    # ------------------------------------------------------------- Dashboard
    ws = wb.create_sheet("Dashboard")
    ws["A1"] = "Finance MIS Dashboard — Khandelwal Trading Co."
    ws["A1"].font = TITLE_FONT
    ws["A2"] = "Focus month (pick one — KPIs follow it):"
    ws["B3"] = FOCUS
    ws["B3"].font = Font(bold=True, size=12)
    dv = DataValidation(type="list",
                        formula1='"' + ",".join(MONTHS) + '"',
                        allow_blank=False)
    dv.error = "Pick a month from the list."
    dv.prompt = "Focus month"
    ws.add_data_validation(dv)
    dv.add("B3")
    kpis = [
        ("Sales (focus month)", "=INDEX(Monthly_PnL!$B$4:$B$9,"
         "MATCH($B$3,Monthly_PnL!$A$4:$A$9,0))", MONEY),
        ("Gross profit (focus month)", "=INDEX(Monthly_PnL!$D$4:$D$9,"
         "MATCH($B$3,Monthly_PnL!$A$4:$A$9,0))", MONEY),
        ("Net profit (focus month)", "=INDEX(Monthly_PnL!$G$4:$G$9,"
         "MATCH($B$3,Monthly_PnL!$A$4:$A$9,0))", MONEY),
        ("Collection efficiency (focus month)",
         "=INDEX(Monthly_PnL!$F$4:$F$9,MATCH($B$3,Monthly_PnL!$A$4:$A$9,0))"
         "/INDEX(Monthly_PnL!$B$4:$B$9,MATCH($B$3,Monthly_PnL!$A$4:$A$9,0))",
         PCT),
        ("Overdue 90+ (as of Ageing!B2)",
         '=INDEX(Ageing!$B$5:$B$10,MATCH("90+",Ageing!$A$5:$A$10,0))', MONEY),
        ("Best branch (net profit, Apr–Sep)",
         '=INDEX(Branch!$A$4:$A$6,MATCH(MAX(Branch!$F$4:$F$6),'
         'Branch!$F$4:$F$6,0))', None),
    ]
    ws["A5"] = "KEY FIGURES"
    ws["A5"].font = Font(bold=True)
    for i, (label, formula, fmt) in enumerate(kpis, start=6):
        ws.cell(row=i, column=1, value=label)
        c = ws.cell(row=i, column=2, value=formula)
        if fmt:
            c.number_format = fmt
        c.font = Font(bold=True, size=12)
    ws.column_dimensions["A"].width = 34
    ws.column_dimensions["B"].width = 20
    # Monthly table (chart source)
    ws["A13"] = "MONTHLY TREND"
    ws["A13"].font = Font(bold=True)
    ws["A14"] = "Month"
    ws["B14"] = "Sales"
    ws["C14"] = "Net Profit"
    style_header(ws, 14, 3)
    for i, m in enumerate(MONTHS, start=15):
        ws.cell(row=i, column=1, value=m)
        ws.cell(row=i, column=2,
               value=f"=Monthly_PnL!B{4 + i - 15}").number_format = MONEY
        ws.cell(row=i, column=3,
               value=f"=Monthly_PnL!G{4 + i - 15}").number_format = MONEY
    # Charts
    ch1 = BarChart()
    ch1.type = "col"
    ch1.title = "Monthly sales vs net profit"
    ch1.y_axis.title = "INR"
    ch1.add_data(Reference(ws, min_col=2, min_row=14, max_row=20),
                 titles_from_data=True)
    ch1.add_data(Reference(ws, min_col=3, min_row=14, max_row=20),
                 titles_from_data=True)
    ch1.set_categories(Reference(ws, min_col=1, min_row=15, max_row=20))
    ch1.shape = 4
    ws.add_chart(ch1, "D5")
    ch2 = PieChart()
    ch2.title = "Net profit by branch"
    labels = Reference(wb["Branch"], min_col=1, min_row=4, max_row=6)
    data = Reference(wb["Branch"], min_col=6, min_row=3, max_row=6)
    ch2.add_data(data, titles_from_data=True)
    ch2.set_categories(labels)
    ws.add_chart(ch2, "D22")
    ch3 = BarChart()
    ch3.type = "col"
    ch3.title = "Outstanding by ageing bucket"
    ch3.y_axis.title = "INR"
    ch3.add_data(Reference(wb["Ageing"], min_col=2, min_row=4, max_row=10),
                 titles_from_data=True)
    ch3.set_categories(
        Reference(wb["Ageing"], min_col=1, min_row=5, max_row=10))
    ws.add_chart(ch3, "D37")

    wb.save(OUT)
    print(f"wrote {OUT} ({len(sales)} sales, {len(expenses)} expenses, "
          f"{len(collections)} collections)")


if __name__ == "__main__":
    build()
