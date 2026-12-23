#!/usr/bin/env python3
"""Three-Year Financial Health Review — fictional demo data + workbook builder.

Input: three years of balance sheet / income statement / cash-flow lines
(hard-coded fictional sample below; replace with client figures).
Output: formula-driven Excel workbook — every ratio, trend, flag and KPI is a
live formula pointing at the Inputs sheet, so new statements flow through.
"""
import json, os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import LineChart, BarChart, Reference
from openpyxl.chart.series import SeriesLabel
from openpyxl.chart.data_source import StrRef
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
YEARS = ["FY2023", "FY2024", "FY2025"]
# Fictional sample: Meridian Components Inc., USD thousands.
IS = [("Revenue", [4200, 4850, 5300]), ("COGS", [2730, 3201, 3710]),
      ("Operating expenses (SG&A)", [840, 970, 1113]), ("Depreciation", [120, 130, 145]),
      ("Interest expense", [90, 105, 140]), ("Tax", [105, 111, 48])]
BS = [("Cash", [380, 320, 210]), ("Accounts receivable", [520, 640, 820]),
      ("Inventory", [610, 720, 910]), ("Net PPE", [1400, 1520, 1680]),
      ("Other assets", [90, 100, 110]), ("Accounts payable", [430, 520, 680]),
      ("Short-term debt", [250, 350, 550]), ("Other current liabilities", [120, 130, 140]),
      ("Long-term debt", [700, 650, 600]), ("Share capital", [600, 600, 600]),
      ("Retained earnings", [900, 1050, 1160])]
CF = [("Cash flow from operations", [480, 390, 260]),
      ("Cash flow from investing", [-230, -250, -305]),
      ("Cash flow from financing", [-190, -200, -65])]
OPENING_CASH = 320

NAVY, TEAL, GREY = "1F3864", "2E75B6", "D9E2F3"
hdr = Font(bold=True, color="FFFFFF"); hdr_fill = PatternFill("solid", fgColor=NAVY)
sub_fill = PatternFill("solid", fgColor=GREY); bold = Font(bold=True)
thin = Border(bottom=Side(style="thin", color="B0B0B0"))
MONEY, PCT, X2, DAYS = '#,##0', '0.0%', '0.00', '#,##0'

def style_header(ws, row, cols):
    for c in range(1, cols + 1):
        cell = ws.cell(row=row, column=c); cell.font = hdr; cell.fill = hdr_fill
        cell.alignment = Alignment(horizontal="center")

def build():
    wb = Workbook(); ws = wb.active; ws.title = "Inputs"
    ws["A1"] = "Meridian Components Inc. (fictional sample) — USD thousands"
    ws["A1"].font = Font(bold=True, size=13, color=NAVY)
    ws["A2"] = "Replace the blue cells with the client's statements; every other sheet recalculates."
    rows = {}  # label -> row
    r = 4
    for title, block in [("INCOME STATEMENT", IS), ("BALANCE SHEET", BS), ("CASH FLOW", CF)]:
        ws.cell(row=r, column=1, value=title).font = bold
        for c, y in enumerate(YEARS, 2): ws.cell(row=r, column=c, value=y)
        style_header(ws, r, 4); r += 1
        for label, vals in block:
            ws.cell(row=r, column=1, value=label); rows[label] = r
            for c, v in enumerate(vals, 2):
                cell = ws.cell(row=r, column=c, value=v); cell.number_format = MONEY
                cell.fill = PatternFill("solid", fgColor="DDEBF7")
            r += 1
        r += 1
    ws.cell(row=r, column=1, value="Opening cash (start FY2023)"); rows["Opening cash"] = r
    ws.cell(row=r, column=2, value=OPENING_CASH).number_format = MONEY
    ws.column_dimensions["A"].width = 38
    for col in "BCD": ws.column_dimensions[col].width = 16
    R = rows
    def ref(label, i): return f"Inputs!{get_column_letter(2+i)}{R[label]}"
    # derived lines (formulas) appended to Inputs
    derived = [
        ("Gross profit", lambda i: f"={ref('Revenue',i)}-{ref('COGS',i)}"),
        ("EBIT", lambda i: f"={ref('Gross profit',i)}-{ref('Operating expenses (SG&A)',i)}-{ref('Depreciation',i)}"),
        ("Net income", lambda i: f"={ref('EBIT',i)}-{ref('Interest expense',i)}-{ref('Tax',i)}"),
        ("Current assets", lambda i: f"={ref('Cash',i)}+{ref('Accounts receivable',i)}+{ref('Inventory',i)}"),
        ("Total assets", lambda i: f"={ref('Current assets',i)}+{ref('Net PPE',i)}+{ref('Other assets',i)}"),
        ("Current liabilities", lambda i: f"={ref('Accounts payable',i)}+{ref('Short-term debt',i)}+{ref('Other current liabilities',i)}"),
        ("Total liabilities", lambda i: f"={ref('Current liabilities',i)}+{ref('Long-term debt',i)}"),
        ("Total equity", lambda i: f"={ref('Share capital',i)}+{ref('Retained earnings',i)}"),
        ("Working capital", lambda i: f"={ref('Current assets',i)}-{ref('Current liabilities',i)}"),
        ("Free cash flow", lambda i: f"={ref('Cash flow from operations',i)}+{ref('Cash flow from investing',i)}"),
    ]
    r += 2; ws.cell(row=r, column=1, value="DERIVED (formulas — do not type over)").font = bold
    for c, y in enumerate(YEARS, 2): ws.cell(row=r, column=c, value=y)
    style_header(ws, r, 4); r += 1
    for label, fn in derived:
        ws.cell(row=r, column=1, value=label).font = bold; R[label] = r
        for i in range(3):
            cell = ws.cell(row=r, column=2+i, value=fn(i)); cell.number_format = MONEY
        r += 1

    # ---- Ratios ----
    rt = wb.create_sheet("Ratios")
    rt["A1"] = "Ratio analysis (all live formulas)"; rt["A1"].font = Font(bold=True, size=13, color=NAVY)
    ratios = [
        ("LIQUIDITY", None, None),
        ("Current ratio", lambda i: f"={ref('Current assets',i)}/{ref('Current liabilities',i)}", X2),
        ("Quick ratio", lambda i: f"=({ref('Cash',i)}+{ref('Accounts receivable',i)})/{ref('Current liabilities',i)}", X2),
        ("Working capital ($000)", lambda i: f"={ref('Working capital',i)}", MONEY),
        ("LEVERAGE & COVERAGE", None, None),
        ("Debt / equity", lambda i: f"={ref('Total liabilities',i)}/{ref('Total equity',i)}", X2),
        ("Liabilities / assets", lambda i: f"={ref('Total liabilities',i)}/{ref('Total assets',i)}", PCT),
        ("Interest coverage (EBIT/interest)", lambda i: f"={ref('EBIT',i)}/{ref('Interest expense',i)}", X2),
        ("PROFITABILITY", None, None),
        ("Gross margin", lambda i: f"={ref('Gross profit',i)}/{ref('Revenue',i)}", PCT),
        ("EBIT margin", lambda i: f"={ref('EBIT',i)}/{ref('Revenue',i)}", PCT),
        ("Net margin", lambda i: f"={ref('Net income',i)}/{ref('Revenue',i)}", PCT),
        ("Return on assets", lambda i: f"={ref('Net income',i)}/{ref('Total assets',i)}", PCT),
        ("Return on equity", lambda i: f"={ref('Net income',i)}/{ref('Total equity',i)}", PCT),
        ("EFFICIENCY", None, None),
        ("Receivable days", lambda i: f"={ref('Accounts receivable',i)}/{ref('Revenue',i)}*365", DAYS),
        ("Inventory days", lambda i: f"={ref('Inventory',i)}/{ref('COGS',i)}*365", DAYS),
        ("Payable days", lambda i: f"={ref('Accounts payable',i)}/{ref('COGS',i)}*365", DAYS),
        ("Cash conversion cycle (days)", lambda i: f"=B{R['Receivable days'] if False else 0}" , DAYS),  # patched below
        ("Asset turnover", lambda i: f"={ref('Revenue',i)}/{ref('Total assets',i)}", X2),
        ("CASH QUALITY & RISK", None, None),
        ("CFO / net income", lambda i: f"={ref('Cash flow from operations',i)}/{ref('Net income',i)}", X2),
        ("Free cash flow ($000)", lambda i: f"={ref('Free cash flow',i)}", MONEY),
        ("Altman Z'' (private-firm)", lambda i: (
            f"=6.56*{ref('Working capital',i)}/{ref('Total assets',i)}"
            f"+3.26*{ref('Retained earnings',i)}/{ref('Total assets',i)}"
            f"+6.72*{ref('EBIT',i)}/{ref('Total assets',i)}"
            f"+1.05*{ref('Total equity',i)}/{ref('Total liabilities',i)}"), X2),
    ]
    r = 3; ratio_rows = {}
    for label, fn, fmt in ratios:
        if fn is None:
            rt.cell(row=r, column=1, value=label).font = bold
            for c in range(1, 5): rt.cell(row=r, column=c).fill = sub_fill
        else:
            rt.cell(row=r, column=1, value=label); ratio_rows[label] = r
            for i in range(3):
                cell = rt.cell(row=r, column=2+i, value=fn(i)); cell.number_format = fmt
        r += 1
    ccc = ratio_rows["Cash conversion cycle (days)"]
    for i in range(3):
        col = get_column_letter(2+i)
        rt.cell(row=ccc, column=2+i,
                value=f"={col}{ratio_rows['Receivable days']}+{col}{ratio_rows['Inventory days']}-{col}{ratio_rows['Payable days']}")
    rt.cell(row=2, column=1, value="Ratio")
    for c, y in enumerate(YEARS, 2): rt.cell(row=2, column=c, value=y)
    style_header(rt, 2, 4); rt.column_dimensions["A"].width = 38
    for col in "BCD": rt.column_dimensions[col].width = 16

    # ---- Trends ----
    tr = wb.create_sheet("Trends")
    tr["A1"] = "Growth & common-size trends"; tr["A1"].font = Font(bold=True, size=13, color=NAVY)
    tr.cell(row=2, column=1, value="Line")
    for c, h in enumerate(["FY2024 growth", "FY2025 growth", "2-yr CAGR", "FY2025 % of revenue/assets"], 2):
        tr.cell(row=2, column=c, value=h)
    style_header(tr, 2, 5)
    trend_lines = ["Revenue", "Gross profit", "EBIT", "Net income", "Total assets",
                   "Total liabilities", "Accounts receivable", "Inventory",
                   "Short-term debt", "Cash flow from operations"]
    r = 3
    for label in trend_lines:
        tr.cell(row=r, column=1, value=label)
        tr.cell(row=r, column=2, value=f"={ref(label,1)}/{ref(label,0)}-1").number_format = PCT
        tr.cell(row=r, column=3, value=f"={ref(label,2)}/{ref(label,0+1)}-1").number_format = PCT
        tr.cell(row=r, column=4, value=f"=({ref(label,2)}/{ref(label,0)})^(1/2)-1").number_format = PCT
        base = "Total assets" if label in ("Total assets", "Total liabilities") else "Revenue"
        tr.cell(row=r, column=5, value=f"={ref(label,2)}/{ref(base,2)}").number_format = PCT
        r += 1
    tr.column_dimensions["A"].width = 34
    for col in "BCDE": tr.column_dimensions[col].width = 20

    # ---- Flags ----
    fl = wb.create_sheet("Risk Flags")
    fl["A1"] = "Rule-based risk flags (FY2025, formula-driven — thresholds in column D)"
    fl["A1"].font = Font(bold=True, size=13, color=NAVY)
    for c, h in enumerate(["Check", "FY2025 value", "Flag", "Rule"], 1):
        fl.cell(row=2, column=c, value=h)
    style_header(fl, 2, 4)
    def rr(label): return f"Ratios!D{ratio_rows[label]}"
    flags = [
        ("Current ratio", rr("Current ratio"), X2, f'=IF(B3<1,"RISK",IF(B3<1.5,"WATCH","OK"))', "RISK <1.0, WATCH <1.5"),
        ("Quick ratio", rr("Quick ratio"), X2, f'=IF(B4<0.8,"RISK",IF(B4<1,"WATCH","OK"))', "RISK <0.8, WATCH <1.0"),
        ("Interest coverage", rr("Interest coverage (EBIT/interest)"), X2, f'=IF(B5<2,"RISK",IF(B5<3,"WATCH","OK"))', "RISK <2x, WATCH <3x"),
        ("Debt / equity", rr("Debt / equity"), X2, f'=IF(B6>1.5,"RISK",IF(B6>1,"WATCH","OK"))', "RISK >1.5, WATCH >1.0"),
        ("Net margin", rr("Net margin"), PCT, f'=IF(B7<0,"RISK",IF(B7<0.05,"WATCH","OK"))', "RISK <0%, WATCH <5%"),
        ("CFO / net income", rr("CFO / net income"), X2, f'=IF(B8<0.8,"RISK",IF(B8<1,"WATCH","OK"))', "RISK <0.8, WATCH <1.0"),
        ("Free cash flow ($000)", rr("Free cash flow ($000)"), MONEY, f'=IF(B9<0,"RISK","OK")', "RISK if negative"),
        ("Altman Z''", rr("Altman Z'' (private-firm)"), X2, f'=IF(B10<1.1,"RISK (distress zone)",IF(B10<2.6,"WATCH (grey zone)","OK (safe zone)"))', "RISK <1.1, WATCH <2.6"),
        ("Receivable days", rr("Receivable days"), DAYS, f'=IF(B11>60,"RISK",IF(B11>45,"WATCH","OK"))', "RISK >60d, WATCH >45d"),
        ("Cash conversion cycle", rr("Cash conversion cycle (days)"), DAYS, f'=IF(B12>90,"RISK",IF(B12>60,"WATCH","OK"))', "RISK >90d, WATCH >60d"),
    ]
    r = 3
    for label, val, fmt, flag, rule in flags:
        fl.cell(row=r, column=1, value=label)
        fl.cell(row=r, column=2, value=f"={val}").number_format = fmt
        fl.cell(row=r, column=3, value=flag).font = bold
        fl.cell(row=r, column=4, value=rule)
        r += 1
    fl.column_dimensions["A"].width = 30; fl.column_dimensions["B"].width = 16
    fl.column_dimensions["C"].width = 24; fl.column_dimensions["D"].width = 28

    # ---- Dashboard ----
    db = wb.create_sheet("Dashboard", 0)
    db["A1"] = "Three-Year Financial Health Review — Dashboard (fictional sample)"
    db["A1"].font = Font(bold=True, size=14, color=NAVY)
    db["A2"] = "Meridian Components Inc. · USD thousands · all figures formula-linked to Inputs"
    kpis = [("Revenue FY2025", f"={ref('Revenue',2)}", MONEY),
            ("Net income FY2025", f"={ref('Net income',2)}", MONEY),
            ("Net margin FY2025", f"={rr('Net margin')}", PCT),
            ("Current ratio FY2025", f"={rr('Current ratio')}", X2),
            ("Interest coverage FY2025", f"={rr('Interest coverage (EBIT/interest)')}", X2),
            ("Altman Z'' FY2025", f"={rr(chr(65)+'ltman Z'+chr(39)*2+' (private-firm)')}", X2),
            ("Free cash flow FY2025", f"={rr('Free cash flow ($000)')}", MONEY),
            ("Cash conversion cycle (days)", f"={rr('Cash conversion cycle (days)')}", DAYS)]
    r = 4
    for label, formula, fmt in kpis:
        db.cell(row=r, column=1, value=label).font = bold
        c = db.cell(row=r, column=2, value=formula); c.number_format = fmt
        c.font = Font(bold=True, size=12, color=TEAL); r += 1
    db["A13"] = "Reading the sample: revenue grows ~12%/yr but gross margin compresses 35%→30%,"
    db["A14"] = "receivables + inventory absorb cash, short-term debt funds the gap, coverage and Z'' fall."
    db["A15"] = "See Ratios / Trends / Risk Flags for the full audit trail; Checks proves the statements tie."
    db.column_dimensions["A"].width = 36; db.column_dimensions["B"].width = 18
    ch1 = LineChart(); ch1.title = "Margins FY2023–FY2025"; ch1.height, ch1.width = 7, 13
    for label in ["Gross margin", "EBIT margin", "Net margin"]:
        data = Reference(rt, min_col=2, max_col=4, min_row=ratio_rows[label])
        ch1.add_data(data, from_rows=True, titles_from_data=False)
        ch1.series[-1].title = SeriesLabel(v=label)
    ch1.set_categories(Reference(rt, min_col=2, max_col=4, min_row=2))
    db.add_chart(ch1, "A17")
    ch2 = BarChart(); ch2.title = "Revenue vs Net income ($000)"; ch2.height, ch2.width = 7, 13
    for label in ["Revenue", "Net income"]:
        data = Reference(ws, min_col=2, max_col=4, min_row=R[label])
        ch2.add_data(data, from_rows=True, titles_from_data=False)
        ch2.series[-1].title = SeriesLabel(v=label)
    ch2.set_categories(Reference(ws, min_col=2, max_col=4, min_row=4))
    db.add_chart(ch2, "A32")

    # ---- Checks ----
    ck = wb.create_sheet("Checks")
    ck["A1"] = "Integrity checks (must all read PASS)"; ck["A1"].font = Font(bold=True, size=13, color=NAVY)
    checks = []
    for i, y in enumerate(YEARS):
        checks.append((f"{y} balance sheet balances (A = L + E)",
                       f'=IF(ROUND({ref("Total assets",i)}-{ref("Total liabilities",i)}-{ref("Total equity",i)},6)=0,"PASS","FAIL")'))
    checks += [
        ("FY2024 cash ties (opening + CFO+CFI+CFF)",
         f'=IF(ROUND({ref("Cash",0)}+{ref("Cash flow from operations",1)}+{ref("Cash flow from investing",1)}+{ref("Cash flow from financing",1)}-{ref("Cash",1)},6)=0,"PASS","FAIL")'),
        ("FY2025 cash ties",
         f'=IF(ROUND({ref("Cash",1)}+{ref("Cash flow from operations",2)}+{ref("Cash flow from investing",2)}+{ref("Cash flow from financing",2)}-{ref("Cash",2)},6)=0,"PASS","FAIL")'),
        ("FY2023 cash ties to opening cash",
         f'=IF(ROUND(Inputs!B{R["Opening cash"]}+{ref("Cash flow from operations",0)}+{ref("Cash flow from investing",0)}+{ref("Cash flow from financing",0)}-{ref("Cash",0)},6)=0,"PASS","FAIL")'),
        ("DuPont FY2025: net margin × turnover × leverage = ROE",
         f'=IF(ROUND({rr("Net margin")}*{rr("Asset turnover")}*{ref("Total assets",2)}/{ref("Total equity",2)}-{rr("Return on equity")},9)=0,"PASS","FAIL")'),
    ]
    r = 3
    for label, formula in checks:
        ck.cell(row=r, column=1, value=label)
        ck.cell(row=r, column=2, value=formula).font = bold; r += 1
    ck.column_dimensions["A"].width = 58; ck.column_dimensions["B"].width = 14
    for s in wb.worksheets: s.sheet_properties.pageSetUpPr.fitToPage = True
    out = os.path.join(HERE, "financial-health-review.xlsx")
    wb.save(out)
    return out

def ground_truth():
    d = {k: v for k, v in IS + BS + CF}
    gt = {}
    for i, y in enumerate(YEARS):
        rev, cogs = d["Revenue"][i], d["COGS"][i]
        gp = rev - cogs; ebit = gp - d["Operating expenses (SG&A)"][i] - d["Depreciation"][i]
        ni = ebit - d["Interest expense"][i] - d["Tax"][i]
        ca = d["Cash"][i] + d["Accounts receivable"][i] + d["Inventory"][i]
        ta = ca + d["Net PPE"][i] + d["Other assets"][i]
        cl = d["Accounts payable"][i] + d["Short-term debt"][i] + d["Other current liabilities"][i]
        tl = cl + d["Long-term debt"][i]; te = d["Share capital"][i] + d["Retained earnings"][i]
        gt[y] = dict(revenue=rev, gross_profit=gp, ebit=ebit, net_income=ni,
                     total_assets=ta, total_liabilities=tl, total_equity=te,
                     current_ratio=ca/cl, net_margin=ni/rev, gross_margin=gp/rev,
                     interest_coverage=ebit/d["Interest expense"][i],
                     roe=ni/te, debt_equity=tl/te,
                     receivable_days=d["Accounts receivable"][i]/rev*365,
                     fcf=d["Cash flow from operations"][i]+d["Cash flow from investing"][i],
                     altman_z=6.56*(ca-cl)/ta + 3.26*d["Retained earnings"][i]/ta
                              + 6.72*ebit/ta + 1.05*te/tl)
    return gt

if __name__ == "__main__":
    path = build()
    gt = ground_truth()
    os.makedirs(os.path.join(HERE, "data"), exist_ok=True)
    with open(os.path.join(HERE, "data", "ground_truth.json"), "w") as f:
        json.dump(gt, f, indent=1)
    print("built", path)
    for y, v in gt.items():
        print(y, {k: (round(x, 4) if isinstance(x, float) else x) for k, x in v.items()})
