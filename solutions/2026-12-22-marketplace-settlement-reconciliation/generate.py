"""Build marketplace-settlement-reconciliation.xlsx — every derived figure is a live formula.

Online sales reconciliation: expected net per order (gross less channel
commission and fixed fee) vs marketplace settlement actually received, with
refund/return deductions separated from unexplained shortfalls.
"""
import csv
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, Reference
from openpyxl.utils import get_column_letter

HERE = Path(__file__).parent
def load(name): return list(csv.DictReader(open(HERE / "data" / name)))
orders, settlements = load("orders.csv"), load("settlements.csv")
NO, NS = len(orders), len(settlements)
OR, SR = NO + 1, NS + 1
keys = sorted({r["order"] for r in orders} | {r["order"] for r in settlements})
chan = {r["order"]: r["channel"] for r in orders}
chan.update({r["order"]: r["channel"] for r in settlements if r["order"] not in chan})
NK, KR = len(keys), len(keys) + 1

NAVY, TEAL, LIGHT = "0F2A44", "0E7C7B", "E8EEF4"
hdr = Font(bold=True, color="FFFFFF"); hdr_fill = PatternFill("solid", fgColor=NAVY)
title = Font(bold=True, size=16, color=NAVY)
kpi_label = Font(bold=True, size=11, color="FFFFFF"); kpi_fill = PatternFill("solid", fgColor=TEAL)
kpi_val = Font(bold=True, size=15, color=NAVY)
thin = Border(*[Side(style="thin", color="B8C4D0")] * 4)
INR = '#,##0'

def style_header(ws, ncols):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=1, column=c)
        cell.font, cell.fill = hdr, hdr_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 32; ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(ncols)}1"

def widths(ws, spec):
    for col, w in spec.items(): ws.column_dimensions[col].width = w

wb = Workbook()
ws = wb.active; ws.title = "Guide"; widths(ws, {"A": 26, "B": 100})
ws["A1"] = "Online Sales Settlement Reconciliation — reference implementation"; ws["A1"].font = title
lines = [
    ("Purpose", "Reconcile marketplace orders against settlements actually received: expected net (gross less channel commission % and fixed fee) compared order-by-order with money received, separating explained deductions (refunds/returns) from unexplained shortfalls worth chasing."),
    ("Data", f"Fully fictional Oct-Dec 2026 data from make_data.py (seed 20261222): {NO} orders across 4 channels, {NS} settlement lines. Known exceptions are injected so every status is exercised. No real store or customer data."),
    ("How it works", "Orders carries live Expected Commission / Expected Net / Month formulas. Recon holds the union of order IDs; Expected, Received and Deductions are SUMIF lookups; Difference, Unexplained and Status are formulas. Channel_Summary and Dashboard aggregate with COUNTIF/SUMIF/SUMIFS. Paste fresh order/settlement extracts over the data rows, extend Recon keys, and everything refreshes."),
    ("Reading it", "MISSING SETTLEMENT = sold but never paid (chase first). SHORT - UNEXPLAINED = paid less than expected with no refund to explain it (raise a claim). SHORT - EXPLAINED = shortfall fully covered by refund/return deductions. ONLY IN SETTLEMENT = money with no order (duplicate remittance?). OVERPAID = received more than expected."),
    ("Checks", "Checks sheet reconciles Recon back to both fact tables; all 7 must read PASS."),
]
r = 3
for k, v in lines:
    ws.cell(row=r, column=1, value=k).font = Font(bold=True, color=NAVY)
    c = ws.cell(row=r, column=2, value=v); c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[r].height = 52; r += 1

# Orders
ws = wb.create_sheet("Orders")
heads = ["Order", "Date", "Channel", "Payment", "Gross (₹)", "Commission %", "Fixed Fee (₹)",
         "Expected Commission (₹)", "Expected Net (₹)", "Month"]
ws.append(heads); style_header(ws, len(heads))
widths(ws, {"A": 12, "B": 12, "C": 15, "D": 11, "E": 13, "F": 13, "G": 13, "H": 20, "I": 16, "J": 10})
for i, row in enumerate(orders, start=2):
    ws.append([row["order"], row["date"], row["channel"], row["payment"], int(row["gross"]),
               int(row["commission_pct"]), int(row["fixed_fee"]),
               f"=ROUND(E{i}*F{i}/100,0)", f"=E{i}-H{i}-G{i}", f"=LEFT(B{i},7)"])
    for col in "EGHI": ws[f"{col}{i}"].number_format = INR

# Settlements
ws = wb.create_sheet("Settlements")
heads = ["Settlement", "Order", "Date", "Channel", "Received (₹)", "Deductions (₹)", "Deduction Reason"]
ws.append(heads); style_header(ws, len(heads))
widths(ws, {"A": 13, "B": 12, "C": 12, "D": 15, "E": 14, "F": 15, "G": 20})
for row in settlements:
    ws.append([row["settlement"], row["order"], row["date"], row["channel"],
               int(row["received"]), int(row["deductions"]), row["deduction_reason"]])
    for col in "EF": ws[f"{col}{ws.max_row}"].number_format = INR

# Recon
ws = wb.create_sheet("Recon")
heads = ["Order", "Channel", "Expected Net (₹)", "Received (₹)", "Difference (₹)",
         "Deductions (₹)", "Unexplained (₹)", "Status"]
ws.append(heads); style_header(ws, len(heads))
widths(ws, {"A": 12, "B": 15, "C": 16, "D": 14, "E": 15, "F": 15, "G": 16, "H": 22})
for i, k in enumerate(keys, start=2):
    ws.append([k, chan[k],
               f"=SUMIF(Orders!$A$2:$A${OR},$A{i},Orders!$I$2:$I${OR})",
               f"=SUMIF(Settlements!$B$2:$B${SR},$A{i},Settlements!$E$2:$E${SR})",
               f"=C{i}-D{i}",
               f"=SUMIF(Settlements!$B$2:$B${SR},$A{i},Settlements!$F$2:$F${SR})",
               f"=E{i}-F{i}",
               f'=IF(C{i}=0,"ONLY IN SETTLEMENT",IF(D{i}=0,"MISSING SETTLEMENT",'
               f'IF(E{i}=0,"MATCHED",IF(E{i}<0,"OVERPAID",'
               f'IF(G{i}=0,"SHORT - EXPLAINED","SHORT - UNEXPLAINED")))))'])
    for col in "CDEFG": ws[f"{col}{i}"].number_format = INR

# Channel summary + status rollup
ws = wb.create_sheet("Channel_Summary"); widths(ws, {"A": 24, "B": 12, "C": 17, "D": 15, "E": 16, "F": 16})
ws["A1"] = "Reconciliation by status"; ws["A1"].font = Font(bold=True, size=13, color=NAVY)
for c, h in enumerate(["Status", "Orders", "Expected (₹)", "Received (₹)", "Difference (₹)", "Unexplained (₹)"], start=1):
    cell = ws.cell(row=2, column=c, value=h); cell.font, cell.fill = hdr, hdr_fill
statuses = ["MATCHED", "SHORT - EXPLAINED", "SHORT - UNEXPLAINED", "MISSING SETTLEMENT", "OVERPAID", "ONLY IN SETTLEMENT"]
for j, s in enumerate(statuses):
    i = 3 + j
    ws.cell(row=i, column=1, value=s)
    ws.cell(row=i, column=2, value=f'=COUNTIF(Recon!$H$2:$H${KR},$A{i})')
    for col, src in [(3, "C"), (4, "D"), (5, "E"), (6, "G")]:
        ws.cell(row=i, column=col,
                value=f'=SUMIF(Recon!$H$2:$H${KR},$A{i},Recon!${src}$2:${src}${KR})').number_format = INR
ws.cell(row=9, column=1, value="TOTAL").font = Font(bold=True)
for col in "BCDEF":
    ws[f"{col}9"] = f"=SUM({col}3:{col}8)"; ws[f"{col}9"].font = Font(bold=True)
    if col != "B": ws[f"{col}9"].number_format = INR

ws["A11"] = "Channel-wise: expected vs received"; ws["A11"].font = Font(bold=True, size=13, color=NAVY)
for c, h in enumerate(["Channel", "Orders", "Gross (₹)", "Expected Net (₹)", "Received (₹)", "Unexplained (₹)"], start=1):
    cell = ws.cell(row=12, column=c, value=h); cell.font, cell.fill = hdr, hdr_fill
for j, ch in enumerate(["Amazon", "Flipkart", "Meesho", "Own Website"]):
    i = 13 + j
    ws.cell(row=i, column=1, value=ch)
    ws.cell(row=i, column=2, value=f'=COUNTIF(Orders!$C$2:$C${OR},$A{i})')
    ws.cell(row=i, column=3, value=f'=SUMIF(Orders!$C$2:$C${OR},$A{i},Orders!$E$2:$E${OR})').number_format = INR
    ws.cell(row=i, column=4, value=f'=SUMIF(Orders!$C$2:$C${OR},$A{i},Orders!$I$2:$I${OR})').number_format = INR
    ws.cell(row=i, column=5, value=f'=SUMIF(Recon!$B$2:$B${KR},$A{i},Recon!$D$2:$D${KR})').number_format = INR
    ws.cell(row=i, column=6, value=f'=SUMIFS(Recon!$G$2:$G${KR},Recon!$B$2:$B${KR},$A{i},Recon!$H$2:$H${KR},"SHORT - UNEXPLAINED")').number_format = INR

# Dashboard
ws = wb.create_sheet("Dashboard"); widths(ws, {"A": 32, "B": 20})
ws["A1"] = "Settlement Reconciliation — Oct-Dec 2026"; ws["A1"].font = title
kpis = [
    ("Gross sales (₹)", f"=SUM(Orders!E2:E{OR})"),
    ("Expected net (₹)", f"=SUM(Orders!I2:I{OR})"),
    ("Received (₹)", f"=SUM(Settlements!E2:E{SR})"),
    ("Matched orders", f'=COUNTIF(Recon!H2:H{KR},"MATCHED")'),
    ("Missing settlements", f'=COUNTIF(Recon!H2:H{KR},"MISSING SETTLEMENT")'),
    ("Missing amount (₹)", f'=SUMIF(Recon!H2:H{KR},"MISSING SETTLEMENT",Recon!C2:C{KR})'),
    ("Short - unexplained orders", f'=COUNTIF(Recon!H2:H{KR},"SHORT - UNEXPLAINED")'),
    ("Unexplained amount (₹)", f'=SUMIF(Recon!H2:H{KR},"SHORT - UNEXPLAINED",Recon!G2:G{KR})'),
    ("Short - explained (refunds)", f'=COUNTIF(Recon!H2:H{KR},"SHORT - EXPLAINED")'),
    ("Only in settlement", f'=COUNTIF(Recon!H2:H{KR},"ONLY IN SETTLEMENT")'),
    ("Match rate %", f"=IFERROR(B6/{NO}*100,0)"),
]
for j, (label, formula) in enumerate(kpis):
    i = 3 + j
    a = ws.cell(row=i, column=1, value=label); a.font, a.fill = kpi_label, kpi_fill
    b = ws.cell(row=i, column=2, value=formula); b.font = kpi_val; b.border = thin
    b.number_format = '#,##0.0' if "%" in label else INR
chart = BarChart(); chart.title = "Orders by status"; chart.style = 10
chart.add_data(Reference(wb["Channel_Summary"], min_col=2, min_row=2, max_row=8), titles_from_data=True)
chart.set_categories(Reference(wb["Channel_Summary"], min_col=1, min_row=3, max_row=8))
chart.height, chart.width = 7, 14
ws.add_chart(chart, "A15")
chart2 = BarChart(); chart2.title = "Expected vs received by channel (₹)"; chart2.style = 10
chart2.add_data(Reference(wb["Channel_Summary"], min_col=4, max_col=5, min_row=12, max_row=16), titles_from_data=True)
chart2.set_categories(Reference(wb["Channel_Summary"], min_col=1, min_row=13, max_row=16))
chart2.height, chart2.width = 7, 14
ws.add_chart(chart2, "A30")

# Checks
ws = wb.create_sheet("Checks"); widths(ws, {"A": 58, "B": 16, "C": 14})
ws.append(["Check", "Value", "Result"]); style_header(ws, 3)
checks = [
    ("Recon expected = Orders expected total", f"=SUM(Recon!C2:C{KR})-SUM(Orders!I2:I{OR})"),
    ("Recon received = Settlements total", f"=SUM(Recon!D2:D{KR})-SUM(Settlements!E2:E{SR})"),
    ("Status counts cover every Recon row", f"=SUM(Channel_Summary!B3:B8)-{NK}"),
    ("Matched rows have zero difference", f'=SUMIF(Recon!H2:H{KR},"MATCHED",Recon!E2:E{KR})'),
    ("Explained rows have zero unexplained", f'=SUMIF(Recon!H2:H{KR},"SHORT - EXPLAINED",Recon!G2:G{KR})'),
    ("Channel orders = total orders", f"=SUM(Channel_Summary!B13:B16)-{NO}"),
    ("Channel expected = Orders expected total", f"=SUM(Channel_Summary!D13:D16)-SUM(Orders!I2:I{OR})"),
]
for j, (label, formula) in enumerate(checks):
    i = 2 + j
    ws.cell(row=i, column=1, value=label)
    ws.cell(row=i, column=2, value=formula).number_format = INR
    ws.cell(row=i, column=3, value=f'=IF(B{i}=0,"PASS","FAIL")').font = Font(bold=True)

wb.save(HERE / "marketplace-settlement-reconciliation.xlsx")
print(f"orders={NO} settlements={NS} recon_keys={NK}")
