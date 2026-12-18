#!/usr/bin/env python3
"""Build nbfc-collections-dashboard.xlsx from data/loans.csv.

Every derived figure is a live Excel formula: DPD and bucket per account,
bucket/agent roll-ups, PAR30 / GNPA KPIs and integrity checks all flow
from the loan book and the as-of date on the Guide sheet (B2). Record a
recovery against Overdue, or move the as-of date, and the pack re-ages.
"""
import csv
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

HERE = Path(__file__).parent
AS_OF = date(2026, 12, 18)
HDR = PatternFill("solid", fgColor="1F4E5F")
HDR_FONT = Font(bold=True, color="FFFFFF")
TITLE = Font(bold=True, size=14, color="1F4E5F")
MONEY = '#,##0'
PCT = '0.0%'
BUCKETS = ["Current", "1-30", "31-60", "61-90", "90+"]
AGENTS = [f"Agent-{i:02d}" for i in range(1, 9)]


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
    with open(HERE / "data" / "loans.csv", newline="") as f:
        loans = list(csv.DictReader(f))
    wb = Workbook()

    ws = wb.active; ws.title = "Guide"
    ws["A1"] = "NBFC Collections Dashboard — DPD buckets, PAR30, GNPA, promise-to-pay"
    ws["A1"].font = TITLE
    ws["A2"] = "As-of date (drives DPD + ageing):"
    ws["B2"] = AS_OF; ws["B2"].number_format = "yyyy-mm-dd"; ws["B2"].font = Font(bold=True)
    lines = [
        "Fictional demonstration loan book: 240 accounts, 5 branches,",
        "5 products, 8 collection agents. All account codes invented;",
        "no real borrower data. Swap in a real CBS extract with the same",
        "columns and the pack works unchanged.",
        "",
        "Loan_Book — one row per account; DPD, bucket (Current / 1-30 /",
        "            31-60 / 61-90 / 90+), NPA flag, PTP status and a",
        "            recovery-priority score are live formulas.",
        "Buckets   — accounts, outstanding and overdue per DPD bucket.",
        "Agents    — per-agent book, overdue, NPA accounts, broken PTPs.",
        "Dashboard — PAR30, GNPA, delinquency and recovery KPIs + chart.",
        "Checks    — integrity checks; every row must read PASS.",
        "",
        "Daily routine: paste the fresh overdue extract into Loan_Book",
        "(copy formulas down), record recoveries against Overdue, move",
        "the as-of date, then work the priority list top-down. No macros.",
    ]
    for i, t in enumerate(lines, 4):
        ws.cell(row=i, column=1, value=t)
    ws.column_dimensions["A"].width = 72
    ws.column_dimensions["B"].width = 16

    lb = wb.create_sheet("Loan_Book")
    header(lb, 1, ["Account", "Branch", "Product", "Agent",
                   "Outstanding (Rs)", "EMI (Rs)", "Overdue (Rs)",
                   "Oldest unpaid due", "Last payment", "PTP date",
                   "DPD", "Bucket", "NPA?", "PTP status", "Priority score"],
           [11, 14, 18, 11, 16, 11, 14, 16, 13, 12, 8, 10, 8, 13, 14])
    for r, ln in enumerate(loans, 2):
        lb.cell(row=r, column=1, value=ln["account"])
        lb.cell(row=r, column=2, value=ln["branch"])
        lb.cell(row=r, column=3, value=ln["product"])
        lb.cell(row=r, column=4, value=ln["agent"])
        for col, key in ((5, "outstanding"), (6, "emi"), (7, "overdue")):
            c = lb.cell(row=r, column=col, value=float(ln[key])); c.number_format = MONEY
        for col, key in ((8, "oldest_due"), (9, "last_payment"), (10, "ptp_date")):
            if ln[key]:
                c = lb.cell(row=r, column=col, value=date.fromisoformat(ln[key]))
                c.number_format = "yyyy-mm-dd"
        lb.cell(row=r, column=11, value=f'=IF($G{r}<=0,0,MAX(0,Guide!$B$2-$H{r}))')
        lb.cell(row=r, column=12, value=(
            f'=IF($K{r}=0,"Current",IF($K{r}<=30,"1-30",IF($K{r}<=60,"31-60",'
            f'IF($K{r}<=90,"61-90","90+"))))'))
        lb.cell(row=r, column=13, value=f'=IF($K{r}>90,"NPA","")')
        lb.cell(row=r, column=14, value=(
            f'=IF($J{r}="","No PTP",IF(AND($J{r}<Guide!$B$2,$G{r}>0),"Broken",'
            f'IF($G{r}<=0,"Kept","Open")))'))
        lb.cell(row=r, column=15, value=f'=ROUND($G{r}/1000+$K{r}*2,0)')
    n = len(loans) + 1
    lb.auto_filter.ref = f"A1:O{n}"

    bk = wb.create_sheet("Buckets")
    header(bk, 1, ["DPD bucket", "Accounts", "Outstanding (Rs)",
                   "Overdue (Rs)", "Share of outstanding"],
           [16, 12, 18, 16, 20])
    for i, b in enumerate(BUCKETS):
        r = 2 + i
        bk.cell(row=r, column=1, value=b)
        bk.cell(row=r, column=2, value=f'=COUNTIF(Loan_Book!$L$2:$L${n},$A{r})')
        bk.cell(row=r, column=3, value=f'=SUMIF(Loan_Book!$L$2:$L${n},$A{r},Loan_Book!$E$2:$E${n})')
        bk.cell(row=r, column=4, value=f'=SUMIF(Loan_Book!$L$2:$L${n},$A{r},Loan_Book!$G$2:$G${n})')
        bk.cell(row=r, column=5, value=f'=IF(SUM($C$2:$C$6)=0,0,$C{r}/SUM($C$2:$C$6))')
        bk.cell(row=r, column=3).number_format = MONEY
        bk.cell(row=r, column=4).number_format = MONEY
        bk.cell(row=r, column=5).number_format = PCT
    bk.cell(row=7, column=1, value="Total").font = Font(bold=True)
    for col in (2, 3, 4):
        c = bk.cell(row=7, column=col, value=f"=SUM({get_column_letter(col)}2:{get_column_letter(col)}6)")
        c.font = Font(bold=True)
        if col > 2: c.number_format = MONEY

    ag = wb.create_sheet("Agents")
    header(ag, 1, ["Agent", "Accounts", "Outstanding (Rs)", "Overdue (Rs)",
                   "NPA accounts", "Broken PTPs"],
           [12, 12, 18, 16, 14, 13])
    for i, a in enumerate(AGENTS):
        r = 2 + i
        ag.cell(row=r, column=1, value=a)
        ag.cell(row=r, column=2, value=f'=COUNTIF(Loan_Book!$D$2:$D${n},$A{r})')
        ag.cell(row=r, column=3, value=f'=SUMIF(Loan_Book!$D$2:$D${n},$A{r},Loan_Book!$E$2:$E${n})')
        ag.cell(row=r, column=4, value=f'=SUMIF(Loan_Book!$D$2:$D${n},$A{r},Loan_Book!$G$2:$G${n})')
        ag.cell(row=r, column=5, value=f'=COUNTIFS(Loan_Book!$D$2:$D${n},$A{r},Loan_Book!$M$2:$M${n},"NPA")')
        ag.cell(row=r, column=6, value=f'=COUNTIFS(Loan_Book!$D$2:$D${n},$A{r},Loan_Book!$N$2:$N${n},"Broken")')
        ag.cell(row=r, column=3).number_format = MONEY
        ag.cell(row=r, column=4).number_format = MONEY

    db = wb.create_sheet("Dashboard")
    db["A1"] = "Collections KPIs"; db["A1"].font = TITLE
    kpis = [
        ("Total accounts", f"=COUNTA(Loan_Book!$A$2:$A${n})", '0'),
        ("Outstanding (Rs)", f"=SUM(Loan_Book!$E$2:$E${n})", MONEY),
        ("Overdue (Rs)", f"=SUM(Loan_Book!$G$2:$G${n})", MONEY),
        ("Delinquent accounts (DPD>0)", f'=COUNTIF(Loan_Book!$K$2:$K${n},">0")', '0'),
        ("PAR30 outstanding (Rs)", f'=SUMIF(Loan_Book!$K$2:$K${n},">30",Loan_Book!$E$2:$E${n})', MONEY),
        ("PAR30 % of outstanding", "=IF(B3=0,0,B6/B3)", PCT),
        ("NPA accounts (DPD>90)", f'=COUNTIF(Loan_Book!$M$2:$M${n},"NPA")', '0'),
        ("NPA outstanding (Rs)", f'=SUMIF(Loan_Book!$K$2:$K${n},">90",Loan_Book!$E$2:$E${n})', MONEY),
        ("GNPA % of outstanding", "=IF(B3=0,0,B9/B3)", PCT),
        ("Broken promises-to-pay", f'=COUNTIF(Loan_Book!$N$2:$N${n},"Broken")', '0'),
        ("Overdue per delinquent account (Rs)", "=IF(B5=0,0,B4/B5)", MONEY),
    ]
    for i, (label, formula, fmt) in enumerate(kpis):
        r = 2 + i
        db.cell(row=r, column=1, value=label)
        c = db.cell(row=r, column=2, value=formula); c.number_format = fmt
        c.font = Font(bold=True)
    db.column_dimensions["A"].width = 42
    db.column_dimensions["B"].width = 20
    chart = BarChart(); chart.title = "Outstanding by DPD bucket (Rs)"
    chart.add_data(Reference(bk, min_col=3, min_row=1, max_row=6), titles_from_data=True)
    chart.set_categories(Reference(bk, min_col=1, min_row=2, max_row=6))
    chart.legend = None
    db.add_chart(chart, "A14")

    ck = wb.create_sheet("Checks")
    header(ck, 1, ["Check", "Result"], [58, 12])
    checks = [
        ("Bucket accounts = total accounts", "=IF(Buckets!B7=Dashboard!B2,\"PASS\",\"FAIL\")"),
        ("Bucket outstanding = loan-book outstanding",
         f"=IF(ABS(Buckets!C7-SUM(Loan_Book!$E$2:$E${n}))<1,\"PASS\",\"FAIL\")"),
        ("Bucket overdue = loan-book overdue",
         f"=IF(ABS(Buckets!D7-SUM(Loan_Book!$G$2:$G${n}))<1,\"PASS\",\"FAIL\")"),
        ("Agent accounts = total accounts", "=IF(SUM(Agents!B2:B9)=Dashboard!B2,\"PASS\",\"FAIL\")"),
        ("Agent overdue = loan-book overdue",
         f"=IF(ABS(SUM(Agents!D2:D9)-SUM(Loan_Book!$G$2:$G${n}))<1,\"PASS\",\"FAIL\")"),
        ("NPA accounts = 90+ bucket accounts", "=IF(Dashboard!B8=Buckets!B6,\"PASS\",\"FAIL\")"),
        ("Current accounts have zero overdue",
         f"=IF(SUMIF(Loan_Book!$L$2:$L${n},\"Current\",Loan_Book!$G$2:$G${n})=0,\"PASS\",\"FAIL\")"),
    ]
    for i, (label, formula) in enumerate(checks):
        ck.cell(row=2 + i, column=1, value=label)
        ck.cell(row=2 + i, column=2, value=formula).font = Font(bold=True)

    out = HERE / "nbfc-collections-dashboard.xlsx"
    wb.save(out)
    print(f"Wrote {out} ({len(loans)} accounts)")


if __name__ == "__main__":
    main()
