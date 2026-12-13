"""DPDP ROPA + DFD Register factory (DashboardForge / RegSetu DPDP module demo).

Builds dpdp-ropa-register.xlsx from data/*.csv: a Record of Processing
Activities (ROPA), a Data Flow inventory (the tabular backbone of DFDs),
a processor/DPA register, a data-principal rights log with SLA flags, and
a formula-driven compliance dashboard. Every flag/KPI is a LIVE Excel
formula over the raw sheets — paste new rows and the dashboard updates.
Works in Excel, LibreOffice and Google Sheets (import the .xlsx).
Sample data is fictional; this is a register template, not legal advice.
"""
import csv
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

HERE = Path(__file__).parent
DATA = HERE / "data"
OUT = HERE / "dpdp-ropa-register.xlsx"
AS_OF = date(2026, 12, 13)
HEAD = PatternFill("solid", fgColor="1F4E5F")
HEAD_FONT = Font(bold=True, color="FFFFFF")
TITLE = Font(bold=True, size=14, color="1F4E5F")
RED = PatternFill("solid", fgColor="F8CBAD")
GREEN = PatternFill("solid", fgColor="C6E0B4")
DATEFMT = "yyyy-mm-dd"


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
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}1"
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    return ws


def main():
    act, flows = load("activities.csv"), load("flows.csv")
    proc, rights = load("processors.csv"), load("rights.csv")
    wb = Workbook()

    # ---------- Guide ----------
    ws = wb.active; ws.title = "Guide"
    ws.column_dimensions["A"].width = 115
    lines = [
        ("DPDP ROPA + DFD Register — Sample NBFC Ltd (fictional)", TITLE),
        (f"As-of date (Dashboard!B2): {AS_OF.isoformat()} — change it and every overdue flag recalculates.", None),
        ("", None),
        ("HOW IT WORKS", Font(bold=True)),
        ("1. ROPA: one row per processing activity. Risk score, flags (missing lawful basis, review overdue, cross-border) are live formulas — never type over columns O–R.", None),
        ("2. Data_Flows: one row per data flow (source → destination). This is the tabular backbone you draw DFDs from; unencrypted flows flag automatically.", None),
        ("3. Processors: every vendor touching personal data, with DPA status/expiry flags.", None),
        ("4. Rights_Log: access/correction/erasure/grievance requests; due date = received + 30 days, overdue flags are formulas.", None),
        ("5. Dashboard + Checks are 100% formula-driven (COUNTIFS over the raw sheets). Checks must read PASS everywhere.", None),
        ("Risk score = sensitivity (1–3) x volume band (<1k=1, 1k-10k=2, 10k-100k=3); >=6 is treated as high-risk for review priority.", None),
        ("Google Sheets: File → Import this .xlsx; formulas carry over. Template only — get DPDP advice for your facts.", None),
    ]
    for i, (text, font) in enumerate(lines, 1):
        c = ws.cell(row=i, column=1, value=text)
        if font: c.font = font
        c.alignment = Alignment(wrap_text=True, vertical="top")

    # ---------- ROPA ----------
    headers = ["ID","Processing activity","Department","Purpose","Data categories","Data subjects",
               "Lawful basis","Sensitivity (1-3)","Volume band","Retention (months)","System",
               "Owner","Review due","Cross-border?","Risk score","Risk band","Flags","Action needed"]
    ws = sheet(wb, "ROPA", headers, [8,34,15,34,34,16,16,11,12,11,16,16,12,11,10,11,30,34])
    for i, a in enumerate(act, 2):
        ws.append([a["id"], a["activity"], a["department"], a["purpose"], a["data_categories"],
                   a["subjects"], a["lawful_basis"], int(a["sensitivity"]), a["volume_band"],
                   int(a["retention_months"]), a["system"], a["owner"],
                   date.fromisoformat(a["review_due"]), a["cross_border"],
                   f'=H{i}*IF(I{i}="<1k",1,IF(I{i}="1k-10k",2,3))',
                   f'=IF(O{i}>=6,"High",IF(O{i}>=3,"Medium","Low"))',
                   f'=TRIM(IF(G{i}="","NO-LAWFUL-BASIS ","")'
                   f'&IF(M{i}<Dashboard!$B$2,"REVIEW-OVERDUE ","")'
                   f'&IF(N{i}="Yes","CROSS-BORDER",""))',
                   f'=IF(G{i}="","Record lawful basis / stop sharing until fixed",'
                   f'IF(M{i}<Dashboard!$B$2,"Owner to re-validate activity & retention",""))'])
        ws.cell(row=i, column=13).number_format = DATEFMT
    n_act = len(act) + 1

    # ---------- Data_Flows ----------
    ws = sheet(wb, "Data_Flows",
               ["ID","From (source)","To (destination)","Data transferred","Channel","Frequency",
                "Encrypted?","Activity ref","Flag"],
               [8,30,32,30,18,14,11,12,22])
    for i, f in enumerate(flows, 2):
        ws.append([f["id"], f["from"], f["to"], f["data"], f["channel"], f["frequency"],
                   f["encrypted"], f["activity_ref"],
                   f'=IF(G{i}="No","UNENCRYPTED-FLOW","")'])
    n_flow = len(flows) + 1

    # ---------- Processors ----------
    ws = sheet(wb, "Processors",
               ["Processor","Service","Data shared","DPA signed?","DPA expiry","Sub-processors?","Location","Flag"],
               [20,24,30,12,12,14,12,24])
    for i, p in enumerate(proc, 2):
        expiry = date.fromisoformat(p["dpa_expiry"]) if p["dpa_expiry"] else None
        ws.append([p["name"], p["service"], p["data_shared"], p["dpa_signed"], expiry,
                   p["sub_processors"], p["location"],
                   f'=TRIM(IF(D{i}<>"Yes","NO-DPA ","")'
                   f'&IF(AND(E{i}<>"",E{i}<Dashboard!$B$2),"DPA-EXPIRED ","")'
                   f'&IF(G{i}="Overseas","OVERSEAS",""))'])
        if expiry: ws.cell(row=i, column=5).number_format = DATEFMT
    n_proc = len(proc) + 1

    # ---------- Rights_Log ----------
    ws = sheet(wb, "Rights_Log",
               ["ID","Request type","Received","Status","Closed","Due (received+30d)","Flag"],
               [8,16,12,10,12,16,20])
    for i, r in enumerate(rights, 2):
        closed = date.fromisoformat(r["closed"]) if r["closed"] else None
        ws.append([r["id"], r["type"], date.fromisoformat(r["received"]), r["status"], closed,
                   f"=C{i}+30",
                   f'=IF(IF(E{i}="",Dashboard!$B$2,E{i})>F{i},"SLA-OVERDUE","")'])
        for col in (3, 5, 6):
            ws.cell(row=i, column=col).number_format = DATEFMT
    n_rights = len(rights) + 1

    # ---------- Dashboard ----------
    ws = wb.create_sheet("Dashboard")
    ws.column_dimensions["A"].width = 46
    ws.column_dimensions["B"].width = 18
    ws.column_dimensions["D"].width = 30
    ws.column_dimensions["E"].width = 14
    ws["A1"] = "DPDP compliance dashboard"; ws["A1"].font = TITLE
    ws["A2"] = "As-of date"; ws["B2"] = AS_OF; ws["B2"].number_format = DATEFMT
    kpis = [
        ("Processing activities (ROPA rows)", f"=COUNTA(ROPA!A2:A{n_act})"),
        ("High-risk activities (score >= 6)", f'=COUNTIF(ROPA!P2:P{n_act},"High")'),
        ("Activities with NO lawful basis recorded", f'=COUNTIF(ROPA!G2:G{n_act},"")'),
        ("Activity reviews overdue", f"=COUNTIF(ROPA!M2:M{n_act},\"<\"&$B$2)"),
        ("Cross-border activities", f'=COUNTIF(ROPA!N2:N{n_act},"Yes")'),
        ("Data flows mapped (DFD inventory)", f"=COUNTA(Data_Flows!A2:A{n_flow})"),
        ("Unencrypted data flows", f'=COUNTIF(Data_Flows!G2:G{n_flow},"No")'),
        ("Processors / vendors", f"=COUNTA(Processors!A2:A{n_proc})"),
        ("Processors without a signed DPA", f'=COUNTIF(Processors!D2:D{n_proc},"<>Yes")'),
        ("DPAs expired", f'=COUNTIFS(Processors!E2:E{n_proc},"<>",Processors!E2:E{n_proc},"<"&$B$2)'),
        ("Rights requests (total)", f"=COUNTA(Rights_Log!A2:A{n_rights})"),
        ("Rights requests open", f'=COUNTIF(Rights_Log!D2:D{n_rights},"Open")'),
        ("Rights requests past 30-day SLA", f'=COUNTIF(Rights_Log!G2:G{n_rights},"SLA-OVERDUE")'),
    ]
    ws["A4"] = "KPI"; ws["B4"] = "Value"
    for c in (ws["A4"], ws["B4"]):
        c.fill, c.font = HEAD, HEAD_FONT
    for i, (label, formula) in enumerate(kpis, 5):
        ws.cell(row=i, column=1, value=label)
        c = ws.cell(row=i, column=2, value=formula)
        c.font = Font(bold=True)
    # Department table for chart
    depts = sorted({a["department"] for a in act})
    ws["D4"] = "Department"; ws["E4"] = "Activities"
    for c in (ws["D4"], ws["E4"]):
        c.fill, c.font = HEAD, HEAD_FONT
    for i, d in enumerate(depts, 5):
        ws.cell(row=i, column=4, value=d)
        ws.cell(row=i, column=5, value=f'=COUNTIF(ROPA!C2:C{n_act},D{i})')
    chart = BarChart(); chart.title = "Processing activities by department"
    chart.add_data(Reference(ws, min_col=5, min_row=4, max_row=4 + len(depts)), titles_from_data=True)
    chart.set_categories(Reference(ws, min_col=4, min_row=5, max_row=4 + len(depts)))
    chart.legend = None
    ws.add_chart(chart, "A20")

    # ---------- Checks ----------
    ws = wb.create_sheet("Checks")
    ws.column_dimensions["A"].width = 58
    ws.column_dimensions["B"].width = 14
    ws["A1"] = "Integrity checks (all must read PASS)"; ws["A1"].font = TITLE
    checks = [
        ("ROPA risk bands sum to activity count",
         f'=IF(COUNTIF(ROPA!P2:P{n_act},"High")+COUNTIF(ROPA!P2:P{n_act},"Medium")'
         f'+COUNTIF(ROPA!P2:P{n_act},"Low")=Dashboard!B5,"PASS","FAIL")'),
        ("Department table sums to activity count",
         f'=IF(SUM(Dashboard!E5:E{4+len(depts)})=Dashboard!B5,"PASS","FAIL")'),
        ("Every flow references a ROPA activity",
         f'=IF(SUMPRODUCT(--ISNA(MATCH(Data_Flows!H2:H{n_flow},ROPA!A2:A{n_act},0)))=0,"PASS","FAIL")'),
        ("Rights open + closed = total",
         f'=IF(COUNTIF(Rights_Log!D2:D{n_rights},"Open")+COUNTIF(Rights_Log!D2:D{n_rights},"Closed")'
         f'=Dashboard!B15,"PASS","FAIL")'),
        ("Dashboard activity KPI matches ROPA rows",
         f'=IF(Dashboard!B5=COUNTA(ROPA!A2:A{n_act}),"PASS","FAIL")'),
    ]
    for i, (label, formula) in enumerate(checks, 3):
        ws.cell(row=i, column=1, value=label)
        c = ws.cell(row=i, column=2, value=formula)
        c.font = Font(bold=True)

    wb.save(OUT)
    print(f"Wrote {OUT} ({len(act)} activities, {len(flows)} flows, "
          f"{len(proc)} processors, {len(rights)} rights requests)")


if __name__ == "__main__":
    main()
