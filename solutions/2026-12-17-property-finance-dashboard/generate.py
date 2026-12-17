#!/usr/bin/env python3
"""Build property-finance-dashboard.xlsx from data/*.csv.

Every derived figure is a live Excel formula (rent roll totals, arrears
ageing, expiry buckets, KPIs, checks) so editing a rent, a payment or a
lease date flows through the whole workbook. The as-of date lives on the
Guide sheet (B2) and drives ageing/expiry.
"""
import csv
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

HERE = Path(__file__).parent
AS_OF = date(2026, 12, 17)
HDR = PatternFill("solid", fgColor="1F4E5F")
HDR_FONT = Font(bold=True, color="FFFFFF")
TITLE = Font(bold=True, size=14, color="1F4E5F")
MONEY = '#,##0'
PCT = '0.0%'


def read_csv(name):
    with open(HERE / "data" / name, newline="") as f:
        return list(csv.DictReader(f))


def header(ws, row, labels, widths=None):
    for c, label in enumerate(labels, 1):
        cell = ws.cell(row=row, column=c, value=label)
        cell.fill, cell.font = HDR, HDR_FONT
        cell.alignment = Alignment(horizontal="center", wrap_text=True)
    if widths:
        for c, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(c)].width = w
    ws.freeze_panes = ws.cell(row=row + 1, column=1).coordinate


def main():
    units = read_csv("rent_roll.csv")
    invoices = read_csv("invoices.csv")
    wb = Workbook()

    # ---- Guide -------------------------------------------------------------
    ws = wb.active; ws.title = "Guide"
    ws["A1"] = "Property Finance Dashboard — rent roll, arrears ageing, lease expiry"
    ws["A1"].font = TITLE
    ws["A2"] = "As-of date (drives ageing + expiry):"
    ws["B2"] = AS_OF; ws["B2"].number_format = "yyyy-mm-dd"; ws["B2"].font = Font(bold=True)
    lines = [
        "Fictional demonstration portfolio: 3 office buildings, 54 units,",
        "6 months of tenant invoices (Jul-Dec 2026). All names invented.",
        "",
        "Rent_Roll  — one row per unit; monthly rent/CAM, days-to-expiry and",
        "             expiry bucket are live formulas. Edit rent/sqm or a",
        "             lease-end date and the dashboard updates.",
        "Ledger     — one row per invoice; outstanding, days overdue and",
        "             ageing bucket are live formulas. Record a payment in",
        "             the Paid column and arrears re-age instantly.",
        "Arrears    — ageing buckets, collection by property, and every",
        "             tenant's outstanding balance (SUMIF from Ledger).",
        "Dashboard  — occupancy, rent roll, deposits, collection rate,",
        "             rent at risk from leases expiring within 90 days.",
        "Checks     — integrity checks; every row must read PASS.",
        "",
        "Monthly reconciliation routine: paste the new month's invoices into",
        "Ledger (copy formulas down), update Paid from bank receipts, move",
        "the as-of date, then read Dashboard + Arrears. No macros needed.",
    ]
    for i, t in enumerate(lines, 4):
        ws.cell(row=i, column=1, value=t)
    ws.column_dimensions["A"].width = 78
    ws.column_dimensions["B"].width = 16

    # ---- Rent_Roll ---------------------------------------------------------
    rr = wb.create_sheet("Rent_Roll")
    header(rr, 1, ["Unit", "Property", "Tenant", "Status", "Area (sqm)",
                   "Rent /sqm/mo ($)", "Monthly rent ($)", "CAM /sqm/mo ($)",
                   "Monthly CAM ($)", "Monthly total ($)", "Deposit held ($)",
                   "Lease start", "Lease end", "Days to expiry", "Expiry bucket",
                   "Annual rent ($)"],
           [10, 18, 26, 11, 11, 15, 15, 14, 14, 15, 15, 12, 12, 14, 14, 15])
    for r, u in enumerate(units, 2):
        rr.cell(row=r, column=1, value=u["unit"])
        rr.cell(row=r, column=2, value=u["property"])
        rr.cell(row=r, column=3, value=u["tenant"] or None)
        rr.cell(row=r, column=4, value=u["status"])
        rr.cell(row=r, column=5, value=float(u["area_sqm"]))
        rr.cell(row=r, column=6, value=float(u["rent_per_sqm"]))
        rr.cell(row=r, column=7, value=f'=IF($D{r}="Occupied",$E{r}*$F{r},0)')
        rr.cell(row=r, column=8, value=float(u["cam_per_sqm"]))
        rr.cell(row=r, column=9, value=f'=IF($D{r}="Occupied",$E{r}*$H{r},0)')
        rr.cell(row=r, column=10, value=f"=$G{r}+$I{r}")
        rr.cell(row=r, column=11, value=float(u["deposit_held"]))
        for col, key in ((12, "lease_start"), (13, "lease_end")):
            if u[key]:
                c = rr.cell(row=r, column=col, value=date.fromisoformat(u[key]))
                c.number_format = "yyyy-mm-dd"
        rr.cell(row=r, column=14, value=f'=IF($M{r}="","",$M{r}-Guide!$B$2)')
        rr.cell(row=r, column=15, value=(
            f'=IF($D{r}="Vacant","Vacant",IF($N{r}<0,"Expired",'
            f'IF($N{r}<=90,"0-90d",IF($N{r}<=180,"91-180d",'
            f'IF($N{r}<=365,"181-365d",">365d")))))'))
        rr.cell(row=r, column=16, value=f"=$G{r}*12")
        for col in (6, 7, 8, 9, 10, 11, 16):
            rr.cell(row=r, column=col).number_format = MONEY
    n_rr = len(units) + 1
    rr.auto_filter.ref = f"A1:P{n_rr}"

    # ---- Ledger ------------------------------------------------------------
    lg = wb.create_sheet("Ledger")
    header(lg, 1, ["Invoice", "Unit", "Property", "Tenant", "Period", "Due date",
                   "Billed ($)", "Paid ($)", "Outstanding ($)", "Days overdue",
                   "Ageing bucket"],
           [14, 10, 18, 26, 12, 12, 13, 13, 15, 13, 14])
    for r, inv in enumerate(invoices, 2):
        lg.cell(row=r, column=1, value=inv["invoice"])
        lg.cell(row=r, column=2, value=inv["unit"])
        lg.cell(row=r, column=3, value=inv["property"])
        lg.cell(row=r, column=4, value=inv["tenant"])
        for col, key in ((5, "period"), (6, "due_date")):
            c = lg.cell(row=r, column=col, value=date.fromisoformat(inv[key]))
            c.number_format = "yyyy-mm-dd"
        lg.cell(row=r, column=7, value=float(inv["billed"]))
        lg.cell(row=r, column=8, value=float(inv["paid"]))
        lg.cell(row=r, column=9, value=f"=$G{r}-$H{r}")
        lg.cell(row=r, column=10, value=f'=IF($I{r}<=0,0,Guide!$B$2-$F{r})')
        lg.cell(row=r, column=11, value=(
            f'=IF($I{r}<=0,"Paid",IF($J{r}<=30,"0-30",IF($J{r}<=60,"31-60",'
            f'IF($J{r}<=90,"61-90","90+"))))'))
        for col in (7, 8, 9):
            lg.cell(row=r, column=col).number_format = MONEY
    n_lg = len(invoices) + 1
    lg.auto_filter.ref = f"A1:K{n_lg}"
    RR = f"Rent_Roll!$A$2:$P${n_rr}"
    LG = f"Ledger!$A$2:$K${n_lg}"

    # ---- Arrears -----------------------------------------------------------
    ar = wb.create_sheet("Arrears")
    ar["A1"] = "Arrears ageing (live from Ledger)"; ar["A1"].font = TITLE
    header(ar, 2, ["Ageing bucket", "Outstanding ($)", "Invoices", "Share"],
           [22, 18, 12, 12, 4, 26, 16, 16, 16, 14])
    buckets = ["0-30", "31-60", "61-90", "90+"]
    for i, b in enumerate(buckets):
        r = 3 + i
        ar.cell(row=r, column=1, value=b)
        ar.cell(row=r, column=2, value=f'=SUMIF(Ledger!$K$2:$K${n_lg},$A{r},Ledger!$I$2:$I${n_lg})')
        ar.cell(row=r, column=3, value=f'=COUNTIF(Ledger!$K$2:$K${n_lg},$A{r})')
        ar.cell(row=r, column=4, value=f'=IF(SUM($B$3:$B$6)=0,0,$B{r}/SUM($B$3:$B$6))')
        ar.cell(row=r, column=2).number_format = MONEY
        ar.cell(row=r, column=4).number_format = PCT
    ar.cell(row=7, column=1, value="Total outstanding").font = Font(bold=True)
    ar.cell(row=7, column=2, value="=SUM($B$3:$B$6)").number_format = MONEY
    ar.cell(row=7, column=2).font = Font(bold=True)

    ar["F1"] = "Collection by property"; ar["F1"].font = TITLE
    for c, label in enumerate(["Property", "Billed ($)", "Paid ($)", "Outstanding ($)",
                               "Collection %"], 6):
        cell = ar.cell(row=2, column=c, value=label)
        cell.fill, cell.font = HDR, HDR_FONT
    props = sorted({u["property"] for u in units})
    for i, p in enumerate(props):
        r = 3 + i
        ar.cell(row=r, column=6, value=p)
        ar.cell(row=r, column=7, value=f'=SUMIF(Ledger!$C$2:$C${n_lg},$F{r},Ledger!$G$2:$G${n_lg})')
        ar.cell(row=r, column=8, value=f'=SUMIF(Ledger!$C$2:$C${n_lg},$F{r},Ledger!$H$2:$H${n_lg})')
        ar.cell(row=r, column=9, value=f"=$G{r}-$H{r}")
        ar.cell(row=r, column=10, value=f'=IF($G{r}=0,0,$H{r}/$G{r})')
        for col in (7, 8, 9):
            ar.cell(row=r, column=col).number_format = MONEY
        ar.cell(row=r, column=10).number_format = PCT

    # Every tenant's balance, worst first (order fixed, amounts live).
    tenant_out = {}
    for inv in invoices:
        tenant_out[inv["tenant"]] = tenant_out.get(inv["tenant"], 0) + \
            float(inv["billed"]) - float(inv["paid"])
    tenants = sorted(tenant_out, key=tenant_out.get, reverse=True)
    ar.cell(row=9, column=1, value="Tenant arrears — chase list (worst first)").font = TITLE
    for c, label in enumerate(["Tenant", "Outstanding ($)", "Open invoices"], 1):
        cell = ar.cell(row=10, column=c, value=label)
        cell.fill, cell.font = HDR, HDR_FONT
    for i, t in enumerate(tenants):
        r = 11 + i
        ar.cell(row=r, column=1, value=t)
        ar.cell(row=r, column=2, value=f'=SUMIF(Ledger!$D$2:$D${n_lg},$A{r},Ledger!$I$2:$I${n_lg})')
        ar.cell(row=r, column=2).number_format = MONEY
        ar.cell(row=r, column=3, value=(
            f'=COUNTIFS(Ledger!$D$2:$D${n_lg},$A{r},Ledger!$I$2:$I${n_lg},">0")'))
    n_tenant_end = 10 + len(tenants)

    # ---- Dashboard ---------------------------------------------------------
    db = wb.create_sheet("Dashboard")
    db["A1"] = "Property finance dashboard"; db["A1"].font = TITLE
    db.column_dimensions["A"].width = 42
    db.column_dimensions["B"].width = 20
    db.column_dimensions["D"].width = 22
    for col in "EFGH":
        db.column_dimensions[col].width = 16
    kpis = [
        ("Total units", f"=COUNTA(Rent_Roll!$A$2:$A${n_rr})", '0'),
        ("Occupied units", f'=COUNTIF(Rent_Roll!$D$2:$D${n_rr},"Occupied")', '0'),
        ("Occupancy", "=IF($B$2=0,0,$B$3/$B$2)", PCT),
        ("Monthly rent roll ($)", f"=SUM(Rent_Roll!$G$2:$G${n_rr})", MONEY),
        ("Monthly CAM recovery ($)", f"=SUM(Rent_Roll!$I$2:$I${n_rr})", MONEY),
        ("Monthly billing total ($)", "=$B$5+$B$6", MONEY),
        ("Annualised rent ($)", "=$B$5*12", MONEY),
        ("Security deposits held ($)", f"=SUM(Rent_Roll!$K$2:$K${n_rr})", MONEY),
        ("Billed Jul-Dec 2026 ($)", f"=SUM(Ledger!$G$2:$G${n_lg})", MONEY),
        ("Collected ($)", f"=SUM(Ledger!$H$2:$H${n_lg})", MONEY),
        ("Outstanding arrears ($)", "=$B$10-$B$11", MONEY),
        ("Collection rate", "=IF($B$10=0,0,$B$11/$B$10)", PCT),
        ("Arrears as months of billing", "=IF($B$7=0,0,$B$12/$B$7)", '0.00'),
        ("Leases expiring within 90 days", f'=COUNTIF(Rent_Roll!$O$2:$O${n_rr},"0-90d")', '0'),
        ("Monthly rent at risk (90d) ($)",
         f'=SUMIF(Rent_Roll!$O$2:$O${n_rr},"0-90d",Rent_Roll!$G$2:$G${n_rr})', MONEY),
        ("Expired leases (holdover)", f'=COUNTIF(Rent_Roll!$O$2:$O${n_rr},"Expired")', '0'),
    ]
    for i, (label, formula, fmt) in enumerate(kpis):
        r = 2 + i
        db.cell(row=r, column=1, value=label)
        c = db.cell(row=r, column=2, value=formula)
        c.number_format = fmt; c.font = Font(bold=True)

    db["D1"] = "By property"; db["D1"].font = TITLE
    for c, label in enumerate(["Property", "Units", "Occupied", "Monthly rent ($)",
                               "Arrears ($)"], 4):
        cell = db.cell(row=2, column=c, value=label)
        cell.fill, cell.font = HDR, HDR_FONT
    for i, p in enumerate(props):
        r = 3 + i
        db.cell(row=r, column=4, value=p)
        db.cell(row=r, column=5, value=f'=COUNTIF(Rent_Roll!$B$2:$B${n_rr},$D{r})')
        db.cell(row=r, column=6, value=(
            f'=COUNTIFS(Rent_Roll!$B$2:$B${n_rr},$D{r},Rent_Roll!$D$2:$D${n_rr},"Occupied")'))
        db.cell(row=r, column=7, value=f'=SUMIF(Rent_Roll!$B$2:$B${n_rr},$D{r},Rent_Roll!$G$2:$G${n_rr})')
        db.cell(row=r, column=8, value=f'=SUMIF(Ledger!$C$2:$C${n_lg},$D{r},Ledger!$I$2:$I${n_lg})')
        db.cell(row=r, column=7).number_format = MONEY
        db.cell(row=r, column=8).number_format = MONEY

    db["D8"] = "Lease expiry profile"; db["D8"].font = TITLE
    for c, label in enumerate(["Expiry bucket", "Units", "Monthly rent ($)"], 4):
        cell = db.cell(row=9, column=c, value=label)
        cell.fill, cell.font = HDR, HDR_FONT
    for i, b in enumerate(["Expired", "0-90d", "91-180d", "181-365d", ">365d", "Vacant"]):
        r = 10 + i
        db.cell(row=r, column=4, value=b)
        # "="& forces exact match: a bare ">365d" criterion is parsed by
        # Excel/LibreOffice as a greater-than comparison, not literal text.
        db.cell(row=r, column=5, value=f'=COUNTIF(Rent_Roll!$O$2:$O${n_rr},"="&$D{r})')
        db.cell(row=r, column=6, value=f'=SUMIF(Rent_Roll!$O$2:$O${n_rr},"="&$D{r},Rent_Roll!$G$2:$G${n_rr})')
        db.cell(row=r, column=6).number_format = MONEY

    chart = BarChart(); chart.title = "Arrears by ageing bucket ($)"
    chart.add_data(Reference(ar, min_col=2, min_row=2, max_row=6), titles_from_data=True)
    chart.set_categories(Reference(ar, min_col=1, min_row=3, max_row=6))
    chart.legend = None; chart.height, chart.width = 7, 13
    db.add_chart(chart, "A19")
    chart2 = BarChart(); chart2.title = "Monthly rent by property ($)"
    chart2.add_data(Reference(db, min_col=7, min_row=2, max_row=5), titles_from_data=True)
    chart2.set_categories(Reference(db, min_col=4, min_row=3, max_row=5))
    chart2.legend = None; chart2.height, chart2.width = 7, 13
    db.add_chart(chart2, "D19")

    # ---- Checks ------------------------------------------------------------
    ck = wb.create_sheet("Checks")
    header(ck, 1, ["Check", "Result"], [72, 14])
    checks = [
        ("Ageing buckets sum to total outstanding",
         f'=IF(ABS(Arrears!$B$7-SUM(Ledger!$I$2:$I${n_lg}))<0.01,"PASS","FAIL")'),
        ("Billed - paid = outstanding",
         f'=IF(ABS((SUM(Ledger!$G$2:$G${n_lg})-SUM(Ledger!$H$2:$H${n_lg}))'
         f'-SUM(Ledger!$I$2:$I${n_lg}))<0.01,"PASS","FAIL")'),
        ("Occupied + vacant = total units",
         f'=IF(COUNTIF(Rent_Roll!$D$2:$D${n_rr},"Occupied")'
         f'+COUNTIF(Rent_Roll!$D$2:$D${n_rr},"Vacant")=COUNTA(Rent_Roll!$A$2:$A${n_rr}),"PASS","FAIL")'),
        ("Property rent split sums to rent roll",
         '=IF(ABS(SUM(Dashboard!$G$3:$G$5)-Dashboard!$B$5)<0.01,"PASS","FAIL")'),
        ("Expiry buckets cover every unit",
         '=IF(SUM(Dashboard!$E$10:$E$15)=Dashboard!$B$2,"PASS","FAIL")'),
        ("Tenant chase list sums to outstanding",
         f'=IF(ABS(SUM(Arrears!$B$11:$B${n_tenant_end})-Arrears!$B$7)<0.01,"PASS","FAIL")'),
        ("No negative deposits or payments",
         f'=IF(COUNTIF(Rent_Roll!$K$2:$K${n_rr},"<0")+COUNTIF(Ledger!$H$2:$H${n_lg},"<0")=0,"PASS","FAIL")'),
    ]
    for i, (label, formula) in enumerate(checks):
        ck.cell(row=2 + i, column=1, value=label)
        ck.cell(row=2 + i, column=2, value=formula).font = Font(bold=True)

    out = HERE / "property-finance-dashboard.xlsx"
    wb.save(out)
    print(f"wrote {out.name}: {len(units)} units, {len(invoices)} invoices")


if __name__ == "__main__":
    main()
