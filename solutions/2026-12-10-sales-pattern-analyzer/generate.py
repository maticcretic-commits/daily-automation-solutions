#!/usr/bin/env python3
"""Build sales-pattern-analyzer.xlsx for SalesPatternForge.

Reads data/sales.csv + data/ground_truth.json and writes a genuine
formula-driven workbook that does the sales-pattern analysis in the
"Analyze Sales Data Patterns" brief (Freelancer ID 40857938):

  Guide         — walkthrough: what this is, how to refresh it, sheet map,
                  and the patterns this demo data actually shows
  Raw_Sales     — invoice lines + live derived columns (Gross, Discount
                  Amt, Net, Month, Weekday, Discount Bucket) + TOTAL row
  Monthly_Trend — SUMIFS by month: Orders, Qty, Gross, Discount, Net,
                  Avg Order Value, MoM growth, SPIKE flag (net > mean+1sd)
  Category      — SUMIFS by category: Orders, Qty, Gross, Discount, Net,
                  Share %, Avg Discount % + TOTAL row
  Region        — SUMIFS by region: Orders, Net, Share %, AOV + TOTAL row
  Weekday       — SUMIFS by weekday: Orders, Net, Share % + TOTAL row
  Discount      — SUMIFS by discount bucket: Orders, Gross, Discount,
                  Avg Discount %, Net + TOTAL row
  Top_Products  — per-product SUMIFS + unique-rank column, then a live
                  Top-10 block (LARGE-free: INDEX/MATCH on unique rank)
  Checks        — 12 integrity checks vs the Python ground truth
  Dashboard     — 6 formula-wired KPIs + monthly table + 3 native charts

Every computed figure is a live A1-style formula (no hard-coded results,
no Table objects, no structured references). SUMIFS ranges use full
column letters on both ends with headroom past the data so pasted daily
dumps keep working. TOTAL rows carry no Month/Category/Region/Weekday/
Bucket value, so they are never double-counted by the SUMIFS.
"""
import csv
import datetime as dt
import json
import os

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.abspath(__file__))
DATA = os.path.join(BASE, "data")
OUT = os.path.join(BASE, "sales-pattern-analyzer.xlsx")

HEAD = 2000  # SUMIFS/COUNTIFS headroom past the data
HDR_FILL = PatternFill("solid", fgColor="1F3864")
HDR_FONT = Font(bold=True, color="FFFFFF")
TITLE_FONT = Font(bold=True, size=14)
MONEY = '"₹"#,##0.00'
MONEY0 = '"₹"#,##0'
PCT = '0.0%'
PCT2 = '0.00%'
WEEKDAYS = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]
BUCKETS = ["No discount", "1-5%", "6-10%", ">10%"]


def load_rows():
    with open(os.path.join(DATA, "sales.csv"), newline="") as f:
        rows = list(csv.DictReader(f))
    for r in rows:
        r["date"] = dt.date.fromisoformat(r["date"])
        r["qty"] = int(r["qty"])
        r["unit_price"] = int(r["unit_price"])
        r["discount_pct"] = float(r["discount_pct"])
    return rows


def load_gt():
    with open(os.path.join(DATA, "ground_truth.json")) as f:
        return json.load(f)


def style_header(ws, row, ncols):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = HDR_FILL
        cell.font = HDR_FONT


def total_row(ws, row, label, sum_cols, first_data_col=1):
    ws.cell(row=row, column=first_data_col, value=label).font = Font(bold=True)
    for col in sum_cols:
        letter = get_column_letter(col)
        first = 2
        last = row - 1
        ws.cell(row=row, column=col,
               value=f"=SUM({letter}{first}:{letter}{last})").font = Font(bold=True)


def build():
    rows = load_rows()
    gt = load_gt()
    n = len(rows)
    last = n + 1  # last data row (row 1 is the header)
    total = n + 2  # TOTAL row

    wb = Workbook()
    # ---------------- Raw_Sales ----------------
    ws = wb.active
    ws.title = "Raw_Sales"
    headers = ["Date", "Invoice", "Product", "Category", "Region",
               "Salesperson", "Qty", "Unit Price", "Discount %", "Gross",
               "Discount Amt", "Net", "Month", "Weekday", "Discount Bucket"]
    ws.append(headers)
    style_header(ws, 1, len(headers))
    for i, r in enumerate(rows, start=2):
        ws.cell(row=i, column=1, value=r["date"]).number_format = "yyyy-mm-dd"
        ws.cell(row=i, column=2, value=r["invoice"])
        ws.cell(row=i, column=3, value=r["product"])
        ws.cell(row=i, column=4, value=r["category"])
        ws.cell(row=i, column=5, value=r["region"])
        ws.cell(row=i, column=6, value=r["salesperson"])
        ws.cell(row=i, column=7, value=r["qty"])
        ws.cell(row=i, column=8, value=r["unit_price"]).number_format = MONEY0
        ws.cell(row=i, column=9,
               value=r["discount_pct"]).number_format = PCT
        ws.cell(row=i, column=10, value=f"=G{i}*H{i}").number_format = MONEY
        ws.cell(row=i, column=11, value=f"=J{i}*I{i}").number_format = MONEY
        ws.cell(row=i, column=12, value=f"=J{i}-K{i}").number_format = MONEY
        ws.cell(row=i, column=13, value=f'=TEXT(A{i},"yyyy-mm")')
        ws.cell(row=i, column=14,
               value=f'=CHOOSE(WEEKDAY(A{i},2),"Mon","Tue","Wed","Thu",'
                     f'"Fri","Sat","Sun")')
        ws.cell(row=i, column=15,
               value=f'=IF(I{i}=0,"No discount",IF(I{i}<=0.05,"1-5%",'
                     f'IF(I{i}<=0.10,"6-10%",">10%")))')
    ws.cell(row=total, column=1, value="TOTAL").font = Font(bold=True)
    for col in (7, 10, 11, 12):
        letter = get_column_letter(col)
        ws.cell(row=total, column=col,
               value=f"=SUM({letter}2:{letter}{last})").font = Font(bold=True)
        ws.cell(row=total, column=col).number_format = MONEY
    ws.cell(row=total, column=7).number_format = '#,##0'
    ws.auto_filter.ref = f"A1:O{last}"
    ws.freeze_panes = "A2"
    widths = [12, 10, 20, 15, 13, 14, 6, 11, 10, 13, 13, 13, 9, 9, 15]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    def sumifs(col_letter, crit_col, crit_cell):
        return (f"=SUMIFS(Raw_Sales!${col_letter}$2:${col_letter}${HEAD},"
                f"Raw_Sales!${crit_col}$2:${crit_col}${HEAD},{crit_cell})")

    def countifs(crit_col, crit_cell):
        return (f"=COUNTIFS(Raw_Sales!${crit_col}$2:${crit_col}${HEAD},"
                f"{crit_cell})")

    # ---------------- Monthly_Trend ----------------
    ws = wb.create_sheet("Monthly_Trend")
    ws.append(["Month", "Orders", "Qty", "Gross", "Discount", "Net",
               "Avg Order Value", "MoM Net Growth", "Spike Flag"])
    style_header(ws, 1, 9)
    months = gt["months"]
    for i, m in enumerate(months, start=2):
        ws.cell(row=i, column=1, value=m)
        ws.cell(row=i, column=2, value=countifs("M", f"$A{i}"))
        ws.cell(row=i, column=3, value=sumifs("G", "M", f"$A{i}"))
        ws.cell(row=i, column=4, value=sumifs("J", "M", f"$A{i}"))
        ws.cell(row=i, column=5, value=sumifs("K", "M", f"$A{i}"))
        ws.cell(row=i, column=6, value=sumifs("L", "M", f"$A{i}"))
        ws.cell(row=i, column=7, value=f"=IF(B{i}=0,\"\",F{i}/B{i})")
        if i == 2:
            ws.cell(row=i, column=8, value="—")
        else:
            ws.cell(row=i, column=8,
                   value=f"=IF(F{i-1}=0,\"\",F{i}/F{i-1}-1)")
        ws.cell(row=i, column=9,
               value=f'=IF(F{i}>AVERAGE($F$2:$F$7)+STDEVP($F$2:$F$7),'
                     f'"SPIKE","")')
        for col in (3, 4, 5, 6, 7):
            ws.cell(row=i, column=col).number_format = MONEY
        ws.cell(row=i, column=8).number_format = PCT
    mt_total = len(months) + 2
    ws.cell(row=mt_total, column=1, value="TOTAL").font = Font(bold=True)
    for col in (2, 3, 4, 5, 6):
        letter = get_column_letter(col)
        ws.cell(row=mt_total, column=col,
               value=f"=SUM({letter}2:{letter}{len(months) + 1})"
               ).font = Font(bold=True)
        ws.cell(row=mt_total, column=col).number_format = MONEY
    ws.cell(row=mt_total, column=7,
           value=f"=IF(B{mt_total}=0,\"\",F{mt_total}/B{mt_total})"
           ).font = Font(bold=True)
    ws.cell(row=mt_total, column=7).number_format = MONEY
    ws.cell(row=mt_total, column=2).number_format = '#,##0'
    ws.cell(row=mt_total, column=3).number_format = '#,##0'
    ws.freeze_panes = "A2"
    for i, w in enumerate([10, 8, 8, 14, 13, 14, 15, 13, 10], start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.conditional_formatting.add(
        f"I2:I{len(months) + 1}",
        CellIsRule(operator="equal", formula=['"SPIKE"'],
                   fill=PatternFill("solid", fgColor="FFC7CE"),
                   font=Font(bold=True, color="9C0006")))

    # ---------------- Category ----------------
    ws = wb.create_sheet("Category")
    ws.append(["Category", "Orders", "Qty", "Gross", "Discount", "Net",
               "Share %", "Avg Discount %"])
    style_header(ws, 1, 8)
    cats = sorted(gt["category"].keys())
    for i, c in enumerate(cats, start=2):
        ws.cell(row=i, column=1, value=c)
        ws.cell(row=i, column=2, value=countifs("D", f"$A{i}"))
        ws.cell(row=i, column=3, value=sumifs("G", "D", f"$A{i}"))
        ws.cell(row=i, column=4, value=sumifs("J", "D", f"$A{i}"))
        ws.cell(row=i, column=5, value=sumifs("K", "D", f"$A{i}"))
        ws.cell(row=i, column=6, value=sumifs("L", "D", f"$A{i}"))
        ws.cell(row=i, column=7, value=f"=IF($F${len(cats) + 2}=0,\"\","
                                       f"F{i}/$F${len(cats) + 2})")
        ws.cell(row=i, column=8, value=f"=IF(D{i}=0,\"\",E{i}/D{i})")
        for col in (3, 4, 5, 6):
            ws.cell(row=i, column=col).number_format = MONEY
        ws.cell(row=i, column=7).number_format = PCT
        ws.cell(row=i, column=8).number_format = PCT
    cat_total = len(cats) + 2
    ws.cell(row=cat_total, column=1, value="TOTAL").font = Font(bold=True)
    for col in (2, 3, 4, 5, 6):
        letter = get_column_letter(col)
        ws.cell(row=cat_total, column=col,
               value=f"=SUM({letter}2:{letter}{len(cats) + 1})"
               ).font = Font(bold=True)
        ws.cell(row=cat_total, column=col).number_format = MONEY
    ws.cell(row=cat_total, column=2).number_format = '#,##0'
    ws.cell(row=cat_total, column=3).number_format = '#,##0'
    ws.cell(row=cat_total, column=7, value=1).number_format = PCT
    ws.cell(row=cat_total, column=7).font = Font(bold=True)
    ws.cell(row=cat_total, column=8,
           value=f"=IF(D{cat_total}=0,\"\",E{cat_total}/D{cat_total})"
           ).font = Font(bold=True)
    ws.cell(row=cat_total, column=8).number_format = PCT
    ws.freeze_panes = "A2"
    for i, w in enumerate([16, 8, 8, 14, 13, 14, 9, 14], start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    # ---------------- Region ----------------
    ws = wb.create_sheet("Region")
    ws.append(["Region", "Orders", "Net", "Share %", "Avg Order Value"])
    style_header(ws, 1, 5)
    regs = sorted(gt["region"].keys())
    for i, reg in enumerate(regs, start=2):
        ws.cell(row=i, column=1, value=reg)
        ws.cell(row=i, column=2, value=countifs("E", f"$A{i}"))
        ws.cell(row=i, column=3, value=sumifs("L", "E", f"$A{i}"))
        ws.cell(row=i, column=4, value=f"=IF($C${len(regs) + 2}=0,\"\","
                                       f"C{i}/$C${len(regs) + 2})")
        ws.cell(row=i, column=5, value=f"=IF(B{i}=0,\"\",C{i}/B{i})")
        ws.cell(row=i, column=3).number_format = MONEY
        ws.cell(row=i, column=5).number_format = MONEY
        ws.cell(row=i, column=4).number_format = PCT
    reg_total = len(regs) + 2
    ws.cell(row=reg_total, column=1, value="TOTAL").font = Font(bold=True)
    for col in (2, 3):
        letter = get_column_letter(col)
        ws.cell(row=reg_total, column=col,
               value=f"=SUM({letter}2:{letter}{len(regs) + 1})"
               ).font = Font(bold=True)
        ws.cell(row=reg_total, column=col).number_format = MONEY
    ws.cell(row=reg_total, column=2).number_format = '#,##0'
    ws.cell(row=reg_total, column=4, value=1).number_format = PCT
    ws.cell(row=reg_total, column=4).font = Font(bold=True)
    ws.cell(row=reg_total, column=5,
           value=f"=IF(B{reg_total}=0,\"\",C{reg_total}/B{reg_total})"
           ).font = Font(bold=True)
    ws.cell(row=reg_total, column=5).number_format = MONEY
    ws.freeze_panes = "A2"
    for i, w in enumerate([14, 8, 15, 9, 15], start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    # ---------------- Weekday ----------------
    ws = wb.create_sheet("Weekday")
    ws.append(["Weekday", "Orders", "Net", "Share %"])
    style_header(ws, 1, 4)
    for i, wd in enumerate(WEEKDAYS, start=2):
        ws.cell(row=i, column=1, value=wd)
        ws.cell(row=i, column=2, value=countifs("N", f"$A{i}"))
        ws.cell(row=i, column=3, value=sumifs("L", "N", f"$A{i}"))
        ws.cell(row=i, column=4, value=f"=IF($C$9=0,\"\",C{i}/$C$9)")
        ws.cell(row=i, column=3).number_format = MONEY
        ws.cell(row=i, column=4).number_format = PCT
    ws.cell(row=9, column=1, value="TOTAL").font = Font(bold=True)
    for col in (2, 3):
        letter = get_column_letter(col)
        ws.cell(row=9, column=col,
               value=f"=SUM({letter}2:{letter}8)").font = Font(bold=True)
        ws.cell(row=9, column=col).number_format = MONEY
    ws.cell(row=9, column=2).number_format = '#,##0'
    ws.cell(row=9, column=4, value=1).number_format = PCT
    ws.cell(row=9, column=4).font = Font(bold=True)
    ws.freeze_panes = "A2"
    for i, w in enumerate([10, 8, 15, 9], start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    # ---------------- Discount ----------------
    ws = wb.create_sheet("Discount")
    ws.append(["Discount Bucket", "Orders", "Gross", "Discount Amt",
               "Avg Discount %", "Net"])
    style_header(ws, 1, 6)
    for i, b in enumerate(BUCKETS, start=2):
        # Criteria use "="&cell so the ">10%" bucket is matched literally
        # (a bare ">10%" criteria would parse as a comparison operator).
        crit = f'"="&$A{i}'
        ws.cell(row=i, column=1, value=b)
        ws.cell(row=i, column=2, value=countifs("O", crit))
        ws.cell(row=i, column=3, value=sumifs("J", "O", crit))
        ws.cell(row=i, column=4, value=sumifs("K", "O", crit))
        ws.cell(row=i, column=5, value=f"=IF(C{i}=0,\"\",D{i}/C{i})")
        ws.cell(row=i, column=6, value=sumifs("L", "O", crit))
        for col in (3, 4, 6):
            ws.cell(row=i, column=col).number_format = MONEY
        ws.cell(row=i, column=5).number_format = PCT
    disc_total = len(BUCKETS) + 2
    ws.cell(row=disc_total, column=1, value="TOTAL").font = Font(bold=True)
    for col in (2, 3, 4, 6):
        letter = get_column_letter(col)
        ws.cell(row=disc_total, column=col,
               value=f"=SUM({letter}2:{letter}{len(BUCKETS) + 1})"
               ).font = Font(bold=True)
        ws.cell(row=disc_total, column=col).number_format = MONEY
    ws.cell(row=disc_total, column=2).number_format = '#,##0'
    ws.cell(row=disc_total, column=5,
           value=f"=IF(C{disc_total}=0,\"\",D{disc_total}/C{disc_total})"
           ).font = Font(bold=True)
    ws.cell(row=disc_total, column=5).number_format = PCT
    ws.freeze_panes = "A2"
    for i, w in enumerate([16, 8, 14, 13, 14, 14], start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    # ---------------- Top_Products ----------------
    ws = wb.create_sheet("Top_Products")
    ws.append(["Product", "Category", "Orders", "Net", "Unique Rank"])
    style_header(ws, 1, 5)
    products = sorted(gt["products"].keys())
    plast = len(products) + 1
    for i, p in enumerate(products, start=2):
        ws.cell(row=i, column=1, value=p)
        ws.cell(row=i, column=2, value=gt["products"][p]["category"])
        ws.cell(row=i, column=3, value=countifs("C", f"$A{i}"))
        ws.cell(row=i, column=4, value=sumifs("L", "C", f"$A{i}"))
        ws.cell(row=i, column=5,
               value=f"=RANK(D{i},$D$2:$D${plast})"
                     f"+COUNTIF($D$2:D{i},D{i})-1")
        ws.cell(row=i, column=4).number_format = MONEY
    top_hdr = plast + 2
    ws.cell(row=top_hdr, column=1,
           value="TOP 10 PRODUCTS BY NET SALES").font = Font(bold=True,
                                                            size=12)
    ws.append([])  # noqa — placeholder keeps row math explicit below
    hdr_row = top_hdr + 1
    for j, h in enumerate(["Rank", "Product", "Category", "Orders", "Net"],
                          start=1):
        ws.cell(row=hdr_row, column=j, value=h)
    style_header(ws, hdr_row, 5)
    for k in range(1, 11):
        r = hdr_row + k
        ws.cell(row=r, column=1, value=k)
        ws.cell(row=r, column=2,
               value=f"=INDEX($A$2:$A${plast},MATCH($A{r},$E$2:$E${plast},0))")
        ws.cell(row=r, column=3,
               value=f"=INDEX($B$2:$B${plast},MATCH($A{r},$E$2:$E${plast},0))")
        ws.cell(row=r, column=4,
               value=f"=INDEX($C$2:$C${plast},MATCH($A{r},$E$2:$E${plast},0))")
        ws.cell(row=r, column=5,
               value=f"=INDEX($D$2:$D${plast},MATCH($A{r},$E$2:$E${plast},0))")
        ws.cell(row=r, column=5).number_format = MONEY
    ws.freeze_panes = "A2"
    for i, w in enumerate([22, 16, 8, 15, 12], start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    # ---------------- Checks ----------------
    ws = wb.create_sheet("Checks")
    ws.append(["Check", "Computed (live formula)", "Expected (ground truth)",
               "Result"])
    style_header(ws, 1, 4)
    top10_net = round(sum(t["net"] for t in gt["top10"]), 2)
    checks = [
        ("Raw rows = invoice count",
         f"=COUNTA(Raw_Sales!$B$2:$B${HEAD})", gt["rows"], "eq"),
        ("Raw gross total ties out",
         f"=Raw_Sales!J{total}", gt["total_gross"], "eq"),
        ("Raw discount total ties out",
         f"=Raw_Sales!K{total}", gt["total_discount"], "eq"),
        ("Raw net total ties out",
         f"=Raw_Sales!L{total}", gt["total_net"], "eq"),
        ("Monthly net sums to raw net",
         f"=SUM(Monthly_Trend!F2:F{len(months) + 1})", gt["total_net"], "eq"),
        ("Category net sums to raw net",
         f"=SUM(Category!F2:F{len(cats) + 1})", gt["total_net"], "eq"),
        ("Region net sums to raw net",
         f"=SUM(Region!C2:C{len(regs) + 1})", gt["total_net"], "eq"),
        ("Weekday net sums to raw net",
         "=SUM(Weekday!C2:C8)", gt["total_net"], "eq"),
        ("Discount-bucket net sums to raw net",
         f"=SUM(Discount!F2:F{len(BUCKETS) + 1})", gt["total_net"], "eq"),
        ("Top-10 net ties out",
         f"=SUM(Top_Products!E{hdr_row + 1}:E{hdr_row + 10})",
         top10_net, "eq"),
        ("Exactly one SPIKE month flagged",
         f'=COUNTIF(Monthly_Trend!I2:I{len(months) + 1},"SPIKE")',
         1, "eq"),
        ("Weekend orders beat weekday average",
         "=((Weekday!B7+Weekday!B8)/2)-AVERAGE(Weekday!B2:B6)",
         0, "gt"),
    ]
    for i, (label, formula, expected, cmp_) in enumerate(checks, start=2):
        ws.cell(row=i, column=1, value=label)
        ws.cell(row=i, column=2, value=formula).number_format = MONEY
        ws.cell(row=i, column=3, value=expected).number_format = MONEY
        if cmp_ == "eq":
            ws.cell(row=i, column=4,
                   value=f'=IF(ABS(B{i}-C{i})<0.01,"PASS","FAIL")')
        else:
            ws.cell(row=i, column=4, value=f'=IF(B{i}>C{i},"PASS","FAIL")')
    ws.cell(row=2, column=2).number_format = '#,##0'
    ws.cell(row=2, column=3).number_format = '#,##0'
    ws.cell(row=12, column=2).number_format = '#,##0'
    ws.cell(row=12, column=3).number_format = '#,##0'
    ws.freeze_panes = "A2"
    ws.column_dimensions["A"].width = 38
    ws.column_dimensions["B"].width = 24
    ws.column_dimensions["C"].width = 24
    ws.column_dimensions["D"].width = 10

    # ---------------- Dashboard ----------------
    ws = wb.create_sheet("Dashboard")
    ws["A1"] = "Sales Pattern Analyzer — Dashboard"
    ws["A1"].font = TITLE_FONT
    kpis = [
        ("Total Net Sales (Apr–Sep 2026)", f"=Raw_Sales!L{total}", MONEY),
        ("Total Orders", f"=COUNTA(Raw_Sales!$B$2:$B${HEAD})", '#,##0'),
        ("Avg Order Value", "=IF(B3=0,\"\",B2/B3)", MONEY),
        ("Best Month (net sales)",
         "=INDEX(Monthly_Trend!A2:A7,MATCH(MAX(Monthly_Trend!F2:F7),"
         "Monthly_Trend!F2:F7,0))", None),
        ("Top Category (net sales)",
         "=INDEX(Category!A2:A6,MATCH(MAX(Category!F2:F6),"
         "Category!F2:F6,0))", None),
        ("Discount Rate",
         f"=IF(Raw_Sales!J{total}=0,\"\",Raw_Sales!K{total}/Raw_Sales!J{total})",
         PCT2),
    ]
    for i, (label, formula, fmt) in enumerate(kpis, start=2):
        ws.cell(row=i, column=1, value=label).font = Font(bold=True)
        c = ws.cell(row=i, column=2, value=formula)
        if fmt:
            c.number_format = fmt
        c.font = Font(bold=True, size=12)
    ws.cell(row=9, column=1, value="Monthly net sales").font = Font(bold=True)
    ws.cell(row=9, column=2, value="Net").font = Font(bold=True)
    for i, m in enumerate(months, start=10):
        ws.cell(row=i, column=1,
               value=f"=Monthly_Trend!A{i - 8}")
        ws.cell(row=i, column=2,
               value=f"=Monthly_Trend!F{i - 8}").number_format = MONEY
    ws.cell(row=16, column=1, value="TOTAL").font = Font(bold=True)
    ws.cell(row=16, column=2, value="=SUM(B10:B15)").font = Font(bold=True)
    ws.cell(row=16, column=2).number_format = MONEY
    ws.column_dimensions["A"].width = 32
    ws.column_dimensions["B"].width = 20

    line = LineChart()
    line.title = "Monthly net sales"
    line.y_axis.title = "Net sales (₹)"
    line.x_axis.title = "Month"
    line.height, line.width = 7.5, 15
    line.add_data(Reference(ws, min_col=2, min_row=9, max_row=15),
                  titles_from_data=True)
    line.set_categories(Reference(ws, min_col=1, min_row=10, max_row=15))
    ws.add_chart(line, "D2")

    pie = PieChart()
    pie.title = "Net sales by category"
    pie.height, pie.width = 7.5, 12
    pie.add_data(Reference(wb["Category"], min_col=6, min_row=1, max_row=6),
                 titles_from_data=True)
    pie.set_categories(Reference(wb["Category"], min_col=1, min_row=2,
                                 max_row=6))
    ws.add_chart(pie, "D18")

    bar = BarChart()
    bar.type = "col"
    bar.title = "Net sales by region"
    bar.y_axis.title = "Net sales (₹)"
    bar.height, bar.width = 7.5, 12
    bar.add_data(Reference(wb["Region"], min_col=3, min_row=1, max_row=5),
                 titles_from_data=True)
    bar.set_categories(Reference(wb["Region"], min_col=1, min_row=2,
                                 max_row=5))
    ws.add_chart(bar, "D33")

    # ---------------- Guide ----------------
    ws = wb.create_sheet("Guide", 0)
    ws["A1"] = "SalesPatternForge — Sales Pattern Analyzer"
    ws["A1"].font = TITLE_FONT
    lines = [
        "",
        "What this is: a working demo of the sales-pattern analysis in the",
        "Freelancer brief 'Analyze Sales Data Patterns' (ID 40857938):",
        "raw sales lines in, summary + charts + KPIs out — every figure a",
        "live Excel formula, nothing hard-coded.",
        "",
        "How to refresh it: paste new invoice lines into Raw_Sales below",
        "the last row (the SUMIFS ranges run to row 2000), then re-check",
        "the Checks sheet — all 12 checks must read PASS.",
        "",
        "Sheet map:",
        "  Raw_Sales     — invoice lines + live Gross / Discount Amt / Net /",
        "                  Month / Weekday / Discount Bucket columns",
        "  Monthly_Trend — orders, qty, gross, discount, net, AOV, MoM",
        "                  growth and a SPIKE flag (net > mean + 1 std dev)",
        "  Category      — net, share % and avg discount % per category",
        "  Region        — net, share % and AOV per region",
        "  Weekday       — orders and net by day of week",
        "  Discount      — orders, gross, discount and net per discount band",
        "  Top_Products  — per-product totals + a live Top-10 block",
        "  Checks        — 12 integrity checks vs an independent Python",
        "                  ground truth (all must read PASS)",
        "  Dashboard     — 6 KPIs + monthly table + 3 native charts",
        "",
        "Patterns this demo data shows (fictional Agarwal Electronics,",
        "Patna, Apr-Sep 2026, 879 invoice lines):",
        "  * June spikes — one 200-unit institutional laptop order lifts",
        "    June net sales past mean + 1 std dev; the SPIKE flag catches it.",
        "  * Weekends outsell weekdays — Sat/Sun average ~161 orders vs",
        "    ~111 on a weekday.",
        "  * September Audio clearance — Audio discounts run 10-25% in Sep,",
        "    visible in the >10% discount bucket.",
        "  * Laptops dominate — the top category by net sales, led by the",
        "    ThinkPad E14.",
        "",
        "Built with Python + openpyxl; verified by LibreOffice headless",
        "recalculation against an independent Python ground truth.",
    ]
    for i, line in enumerate(lines, start=2):
        ws.cell(row=i, column=1, value=line)
    ws.column_dimensions["A"].width = 78
    ws.sheet_properties.pageSetUpPr.fitToPage = True

    wb.save(OUT)
    print(f"wrote {OUT} ({n} rows, {len(wb.sheetnames)} sheets)")


if __name__ == "__main__":
    build()
