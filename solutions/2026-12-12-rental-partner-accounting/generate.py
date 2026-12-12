"""RentPartnerForge — rental property + partner accounting workbook factory.

Builds rental-partner-accounting.xlsx from data/*.csv. Every summary cell is a
LIVE Excel formula (SUMIFS/COUNTIFS/INDEX-MATCH) over the Raw_* sheets, so
pasting new collections/expenses updates the dashboard with no re-run.
Works identically in Excel, LibreOffice and Google Sheets (import the .xlsx).
"""
import csv
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

HERE = Path(__file__).parent
DATA = HERE / "data"
OUT = HERE / "rental-partner-accounting.xlsx"
MONTHS = ["2026-04", "2026-05", "2026-06", "2026-07", "2026-08", "2026-09"]
PROPERTIES = ["Marina Heights", "Al Noor Residency", "Palm Court Villas"]
PARTNERS = [("Partner A", 0.50), ("Partner B", 0.30), ("Partner C", 0.20)]
HEAD = PatternFill("solid", fgColor="1F4E5F")
HEAD_FONT = Font(bold=True, color="FFFFFF")
TITLE = Font(bold=True, size=14, color="1F4E5F")
MONEY = '#,##0'
PCT = '0.0%'


def load(name):
    with open(DATA / name, newline="") as f:
        return list(csv.DictReader(f))


def sheet(wb, title, headers, widths, first=False):
    ws = wb.active if first else wb.create_sheet()
    ws.title = title
    ws.append(headers)
    for c in ws[1]:
        c.fill, c.font = HEAD, HEAD_FONT
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.freeze_panes = "A2"
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    return ws


def total_row(ws, row, label_col, formula_cols):
    ws.cell(row=row, column=label_col, value="TOTAL").font = Font(bold=True)
    for col, formula in formula_cols.items():
        c = ws.cell(row=row, column=col, value=formula)
        c.font, c.number_format = Font(bold=True), MONEY


def main():
    units, due = load("units.csv"), load("rent_due.csv")
    coll, exp, txns = load("collections.csv"), load("expenses.csv"), load("partner_txns.csv")
    wb = Workbook()

    # Guide
    ws = wb.active; ws.title = "Guide"
    ws.column_dimensions["A"].width = 110
    lines = [
        ("RentPartnerForge — Rental Property & Partner Accounting", TITLE),
        ("Sample: 3 properties, 24 units, Apr–Sep 2026 (AED). Fictional seeded data — replace with your own.", None),
        ("", None),
        ("HOW IT WORKS", Font(bold=True)),
        ("1. Raw_Units: one row per unit (tenant, monthly rent, status). Edit rents/status here.", None),
        ("2. Raw_RentDue: one row per unit-month. Collected / Outstanding / Status are live formulas — never type over them.", None),
        ("3. Raw_Collections: paste each rent receipt (unit, month it pays for, date, amount). Dashboard updates itself.", None),
        ("4. Raw_Expenses: paste expenses by month/property/category.", None),
        ("5. Raw_PartnerTxns: partner capital in and drawings out. Shares live on Partner_Balances.", None),
        ("6. Monthly_PnL, Occupancy, Arrears, Partner_Balances, Checks, Dashboard are 100% formula-driven.", None),
        ("Google Sheets: File → Import this .xlsx; all formulas (SUMIFS/COUNTIFS) carry over. A linked Form can append to Raw_Collections.", None),
        ("Checks sheet must read PASS everywhere; a FAIL means raw data and summaries disagree (usually a typed-over formula).", None),
    ]
    for i, (text, font) in enumerate(lines, 1):
        c = ws.cell(row=i, column=1, value=text)
        if font: c.font = font
        c.alignment = Alignment(wrap_text=True, vertical="top")

    # Raw_Units
    ws = sheet(wb, "Raw_Units", ["Unit ID", "Property", "Unit No", "Type", "Tenant",
                                 "Monthly Rent (AED)", "Status", "Lease Start"],
               [10, 22, 10, 10, 16, 18, 11, 13])
    for u in units:
        ws.append([u["unit_id"], u["property"], u["unit_no"], u["type"], u["tenant"],
                   int(u["monthly_rent_aed"]), u["status"], u["lease_start"]])
    nU = len(units) + 1

    # Raw_Collections (before RentDue so ranges known)
    ws = sheet(wb, "Raw_Collections", ["Collection ID", "Unit ID", "Month", "Date Received",
                                       "Amount (AED)", "Mode"], [14, 10, 10, 15, 14, 16])
    for c in coll:
        ws.append([c["collection_id"], c["unit_id"], c["month"], c["date_received"],
                   int(c["amount_aed"]), c["mode"]])
    nC = len(coll) + 1

    # Raw_RentDue with live Collected/Outstanding/Status
    ws = sheet(wb, "Raw_RentDue", ["Unit ID", "Property", "Tenant", "Month", "Rent Due (AED)",
                                   "Collected (AED)", "Outstanding (AED)", "Status"],
               [10, 22, 16, 10, 15, 16, 17, 12])
    for i, d in enumerate(due, 2):
        ws.cell(row=i, column=1, value=d["unit_id"])
        ws.cell(row=i, column=2, value=f'=INDEX(Raw_Units!$B$2:$B${nU},MATCH($A{i},Raw_Units!$A$2:$A${nU},0))')
        ws.cell(row=i, column=3, value=f'=INDEX(Raw_Units!$E$2:$E${nU},MATCH($A{i},Raw_Units!$A$2:$A${nU},0))')
        ws.cell(row=i, column=4, value=d["month"])
        ws.cell(row=i, column=5, value=int(d["rent_due_aed"])).number_format = MONEY
        ws.cell(row=i, column=6, value=f'=SUMIFS(Raw_Collections!$E$2:$E${nC},Raw_Collections!$B$2:$B${nC},$A{i},Raw_Collections!$C$2:$C${nC},$D{i})').number_format = MONEY
        ws.cell(row=i, column=7, value=f'=$E{i}-$F{i}').number_format = MONEY
        ws.cell(row=i, column=8, value=f'=IF($G{i}<=0,"Paid",IF($F{i}>0,"Part-paid","Unpaid"))')
    nD = len(due) + 1
    total_row(ws, nD + 1, 4, {5: f"=SUM(E2:E{nD})", 6: f"=SUM(F2:F{nD})", 7: f"=SUM(G2:G{nD})"})

    # Raw_Expenses
    ws = sheet(wb, "Raw_Expenses", ["Expense ID", "Month", "Date", "Property", "Category", "Amount (AED)"],
               [12, 10, 12, 22, 18, 14])
    for e in exp:
        ws.append([e["expense_id"], e["month"], e["date"], e["property"], e["category"], int(e["amount_aed"])])
    nE = len(exp) + 1

    # Raw_PartnerTxns
    ws = sheet(wb, "Raw_PartnerTxns", ["Txn ID", "Partner", "Date", "Type", "Amount (AED)"],
               [10, 14, 12, 12, 14])
    for t in txns:
        ws.append([t["txn_id"], t["partner"], t["date"], t["type"], int(t["amount_aed"])])
    nT = len(txns) + 1

    # Monthly_PnL
    ws = sheet(wb, "Monthly_PnL", ["Month", "Rent Due", "Collected", "Collection %",
                                   "Outstanding", "Expenses", "Net (Collected-Expenses)"],
               [12, 14, 14, 14, 14, 14, 24])
    for i, m in enumerate(MONTHS, 2):
        ws.cell(row=i, column=1, value=m)
        ws.cell(row=i, column=2, value=f'=SUMIFS(Raw_RentDue!$E$2:$E${nD},Raw_RentDue!$D$2:$D${nD},$A{i})').number_format = MONEY
        ws.cell(row=i, column=3, value=f'=SUMIFS(Raw_RentDue!$F$2:$F${nD},Raw_RentDue!$D$2:$D${nD},$A{i})').number_format = MONEY
        ws.cell(row=i, column=4, value=f'=IF($B{i}=0,0,$C{i}/$B{i})').number_format = PCT
        ws.cell(row=i, column=5, value=f'=$B{i}-$C{i}').number_format = MONEY
        ws.cell(row=i, column=6, value=f'=SUMIFS(Raw_Expenses!$F$2:$F${nE},Raw_Expenses!$B$2:$B${nE},$A{i})').number_format = MONEY
        ws.cell(row=i, column=7, value=f'=$C{i}-$F{i}').number_format = MONEY
    tr = len(MONTHS) + 2
    total_row(ws, tr, 1, {2: f"=SUM(B2:B{tr-1})", 3: f"=SUM(C2:C{tr-1})",
                          5: f"=SUM(E2:E{tr-1})", 6: f"=SUM(F2:F{tr-1})", 7: f"=SUM(G2:G{tr-1})"})
    ws.cell(row=tr, column=4, value=f"=IF(B{tr}=0,0,C{tr}/B{tr})").number_format = PCT

    # Occupancy by property
    ws = sheet(wb, "Occupancy", ["Property", "Units", "Occupied", "Vacant", "Occupancy %",
                                 "Contracted Rent / Month", "Potential Rent / Month", "Vacancy Loss / Month"],
               [24, 9, 11, 9, 13, 22, 22, 20])
    for i, p in enumerate(PROPERTIES, 2):
        ws.cell(row=i, column=1, value=p)
        ws.cell(row=i, column=2, value=f'=COUNTIF(Raw_Units!$B$2:$B${nU},$A{i})')
        ws.cell(row=i, column=3, value=f'=COUNTIFS(Raw_Units!$B$2:$B${nU},$A{i},Raw_Units!$G$2:$G${nU},"Occupied")')
        ws.cell(row=i, column=4, value=f'=$B{i}-$C{i}')
        ws.cell(row=i, column=5, value=f'=IF($B{i}=0,0,$C{i}/$B{i})').number_format = PCT
        ws.cell(row=i, column=6, value=f'=SUMIFS(Raw_Units!$F$2:$F${nU},Raw_Units!$B$2:$B${nU},$A{i},Raw_Units!$G$2:$G${nU},"Occupied")').number_format = MONEY
        ws.cell(row=i, column=7, value=f'=SUMIF(Raw_Units!$B$2:$B${nU},$A{i},Raw_Units!$F$2:$F${nU})').number_format = MONEY
        ws.cell(row=i, column=8, value=f'=$G{i}-$F{i}').number_format = MONEY
    tr = len(PROPERTIES) + 2
    total_row(ws, tr, 1, {2: f"=SUM(B2:B{tr-1})", 3: f"=SUM(C2:C{tr-1})", 4: f"=SUM(D2:D{tr-1})",
                          6: f"=SUM(F2:F{tr-1})", 7: f"=SUM(G2:G{tr-1})", 8: f"=SUM(H2:H{tr-1})"})
    ws.cell(row=tr, column=5, value=f"=IF(B{tr}=0,0,C{tr}/B{tr})").number_format = PCT

    # Arrears by unit
    ws = sheet(wb, "Arrears", ["Unit ID", "Property", "Tenant", "Total Due", "Total Collected",
                               "Outstanding", "Months In Arrears", "Status"],
               [10, 22, 16, 14, 16, 14, 17, 12])
    occupied = [u for u in units if u["status"] == "Occupied"]
    for i, u in enumerate(occupied, 2):
        ws.cell(row=i, column=1, value=u["unit_id"])
        ws.cell(row=i, column=2, value=u["property"])
        ws.cell(row=i, column=3, value=u["tenant"])
        ws.cell(row=i, column=4, value=f'=SUMIF(Raw_RentDue!$A$2:$A${nD},$A{i},Raw_RentDue!$E$2:$E${nD})').number_format = MONEY
        ws.cell(row=i, column=5, value=f'=SUMIF(Raw_RentDue!$A$2:$A${nD},$A{i},Raw_RentDue!$F$2:$F${nD})').number_format = MONEY
        ws.cell(row=i, column=6, value=f'=$D{i}-$E{i}').number_format = MONEY
        ws.cell(row=i, column=7, value=f'=COUNTIFS(Raw_RentDue!$A$2:$A${nD},$A{i},Raw_RentDue!$G$2:$G${nD},">0")')
        ws.cell(row=i, column=8, value=f'=IF($F{i}<=0,"Clear","In arrears")')
    tr = len(occupied) + 2
    total_row(ws, tr, 3, {4: f"=SUM(D2:D{tr-1})", 5: f"=SUM(E2:E{tr-1})", 6: f"=SUM(F2:F{tr-1})"})
    ws.cell(row=tr, column=7, value=f'=COUNTIF(H2:H{tr-1},"In arrears")').font = Font(bold=True)

    # Partner_Balances
    ws = sheet(wb, "Partner_Balances", ["Partner", "Share %", "Capital In", "Share of Net Profit",
                                        "Drawings", "Cash Balance (Capital+Profit-Drawings)"],
               [16, 10, 14, 20, 14, 36])
    pnl_total = len(MONTHS) + 2
    for i, (name, share) in enumerate(PARTNERS, 2):
        ws.cell(row=i, column=1, value=name)
        ws.cell(row=i, column=2, value=share).number_format = PCT
        ws.cell(row=i, column=3, value=f'=SUMIFS(Raw_PartnerTxns!$E$2:$E${nT},Raw_PartnerTxns!$B$2:$B${nT},$A{i},Raw_PartnerTxns!$D$2:$D${nT},"Capital")').number_format = MONEY
        ws.cell(row=i, column=4, value=f'=$B{i}*Monthly_PnL!$G${pnl_total}').number_format = MONEY
        ws.cell(row=i, column=5, value=f'=SUMIFS(Raw_PartnerTxns!$E$2:$E${nT},Raw_PartnerTxns!$B$2:$B${nT},$A{i},Raw_PartnerTxns!$D$2:$D${nT},"Drawing")').number_format = MONEY
        ws.cell(row=i, column=6, value=f'=$C{i}+$D{i}-$E{i}').number_format = MONEY
    tr = len(PARTNERS) + 2
    total_row(ws, tr, 1, {3: f"=SUM(C2:C{tr-1})", 4: f"=SUM(D2:D{tr-1})",
                          5: f"=SUM(E2:E{tr-1})", 6: f"=SUM(F2:F{tr-1})"})
    ws.cell(row=tr, column=2, value=f"=SUM(B2:B{tr-1})").number_format = PCT

    # Checks
    ws = sheet(wb, "Checks", ["#", "Check", "Expected", "Actual", "Result"], [5, 58, 16, 16, 10])
    occ_tr, arr_tr, pb_tr = len(PROPERTIES) + 2, len(occupied) + 2, len(PARTNERS) + 2
    checks = [
        ("Rent due: Monthly_PnL total = Raw_RentDue total", f"=Raw_RentDue!E{nD+1}", f"=Monthly_PnL!B{pnl_total}"),
        ("Collected: Monthly_PnL = Raw_Collections sum", f"=SUM(Raw_Collections!E2:E{nC})", f"=Monthly_PnL!C{pnl_total}"),
        ("Outstanding = Due - Collected", f"=Monthly_PnL!B{pnl_total}-Monthly_PnL!C{pnl_total}", f"=Monthly_PnL!E{pnl_total}"),
        ("Expenses: Monthly_PnL = Raw_Expenses sum", f"=SUM(Raw_Expenses!F2:F{nE})", f"=Monthly_PnL!F{pnl_total}"),
        ("Net = Collected - Expenses", f"=Monthly_PnL!C{pnl_total}-Monthly_PnL!F{pnl_total}", f"=Monthly_PnL!G{pnl_total}"),
        ("Arrears outstanding = Monthly_PnL outstanding", f"=Monthly_PnL!E{pnl_total}", f"=Arrears!F{arr_tr}"),
        ("Occupied + Vacant = Total units", f"=Occupancy!B{occ_tr}", f"=Occupancy!C{occ_tr}+Occupancy!D{occ_tr}"),
        ("Partner shares sum to 100% (x1000)", "1000", f"=ROUND(Partner_Balances!B{pb_tr}*1000,0)"),
        ("Profit shares sum = Net profit", f"=Monthly_PnL!G{pnl_total}", f"=Partner_Balances!D{pb_tr}"),
        ("Partner balances = Capital + Net - Drawings",
         f"=Partner_Balances!C{pb_tr}+Monthly_PnL!G{pnl_total}-Partner_Balances!E{pb_tr}",
         f"=Partner_Balances!F{pb_tr}"),
    ]
    for i, (label, expected, actual) in enumerate(checks, 2):
        ws.cell(row=i, column=1, value=i - 1)
        ws.cell(row=i, column=2, value=label)
        ws.cell(row=i, column=3, value=f"={expected}" if not expected.startswith("=") else expected).number_format = MONEY
        ws.cell(row=i, column=4, value=actual).number_format = MONEY
        ws.cell(row=i, column=5, value=f'=IF(ROUND($C{i}-$D{i},2)=0,"PASS","FAIL")')

    # Dashboard
    ws = wb.create_sheet("Dashboard")
    ws.column_dimensions["A"].width = 34
    ws.column_dimensions["B"].width = 20
    ws.column_dimensions["C"].width = 34
    ws.column_dimensions["D"].width = 20
    ws["A1"] = "Rental & Partner Accounting Dashboard (Apr–Sep 2026, AED)"
    ws["A1"].font = TITLE
    ws.merge_cells("A1:D1")
    ws["A3"] = "Focus month (pick):"; ws["B3"] = MONTHS[-1]
    dv = DataValidation(type="list", formula1='"' + ",".join(MONTHS) + '"')
    ws.add_data_validation(dv); dv.add(ws["B3"])
    kpis = [
        ("Total rent due (6 mo)", f"=Monthly_PnL!B{pnl_total}", MONEY),
        ("Total collected", f"=Monthly_PnL!C{pnl_total}", MONEY),
        ("Collection %", f"=Monthly_PnL!D{pnl_total}", PCT),
        ("Outstanding / arrears", f"=Monthly_PnL!E{pnl_total}", MONEY),
        ("Units in arrears", f"=Arrears!G{arr_tr}", '0'),
        ("Occupancy %", f"=Occupancy!E{occ_tr}", PCT),
        ("Vacancy loss / month", f"=Occupancy!H{occ_tr}", MONEY),
        ("Net profit (6 mo)", f"=Monthly_PnL!G{pnl_total}", MONEY),
    ]
    for i, (label, formula, fmt) in enumerate(kpis, 5):
        ws.cell(row=i, column=1, value=label).font = Font(bold=True)
        ws.cell(row=i, column=2, value=formula).number_format = fmt
    focus = [
        ("Focus-month rent due", f'=SUMIFS(Raw_RentDue!$E$2:$E${nD},Raw_RentDue!$D$2:$D${nD},$B$3)', MONEY),
        ("Focus-month collected", f'=SUMIFS(Raw_RentDue!$F$2:$F${nD},Raw_RentDue!$D$2:$D${nD},$B$3)', MONEY),
        ("Focus-month collection %", "=IF(D5=0,0,D6/D5)", PCT),
        ("Focus-month expenses", f'=SUMIFS(Raw_Expenses!$F$2:$F${nE},Raw_Expenses!$B$2:$B${nE},$B$3)', MONEY),
        ("Focus-month net", "=D6-D8", MONEY),
        ("Partner cash balances (total)", f"=Partner_Balances!F{pb_tr}", MONEY),
        ("Checks passing", f'=COUNTIF(Checks!E2:E{len(checks)+1},"PASS")&" / {len(checks)}"', None),
    ]
    for i, (label, formula, fmt) in enumerate(focus, 5):
        ws.cell(row=i, column=3, value=label).font = Font(bold=True)
        c = ws.cell(row=i, column=4, value=formula)
        if fmt: c.number_format = fmt
    bar = BarChart(); bar.title = "Rent Due vs Collected by Month"; bar.style = 10
    bar.add_data(Reference(wb["Monthly_PnL"], min_col=2, max_col=3, min_row=1, max_row=len(MONTHS) + 1),
                 titles_from_data=True)
    bar.set_categories(Reference(wb["Monthly_PnL"], min_col=1, min_row=2, max_row=len(MONTHS) + 1))
    ws.add_chart(bar, "A14")
    line = LineChart(); line.title = "Monthly Net (Collected - Expenses)"; line.style = 10
    line.add_data(Reference(wb["Monthly_PnL"], min_col=7, min_row=1, max_row=len(MONTHS) + 1),
                  titles_from_data=True)
    line.set_categories(Reference(wb["Monthly_PnL"], min_col=1, min_row=2, max_row=len(MONTHS) + 1))
    ws.add_chart(line, "A30")
    occ = BarChart(); occ.title = "Occupied vs Vacant Units by Property"; occ.style = 10
    occ.add_data(Reference(wb["Occupancy"], min_col=3, max_col=4, min_row=1, max_row=len(PROPERTIES) + 1),
                 titles_from_data=True)
    occ.set_categories(Reference(wb["Occupancy"], min_col=1, min_row=2, max_row=len(PROPERTIES) + 1))
    ws.add_chart(occ, "I14")

    wb.active = wb["Dashboard"]
    wb.save(OUT)
    print(f"wrote {OUT} sheets={wb.sheetnames}")


if __name__ == "__main__":
    main()
