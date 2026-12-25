#!/usr/bin/env python3
"""SaaS-style financial model workbook (fictional NovaIQ).

FY2023-FY2025 actuals, FY2026E-FY2028E projections. Blue cells are inputs;
every other number is a live Excel formula. Money in INR lakh unless stated.
Run: python3 generate.py  ->  saas-financial-model.xlsx + data/ground_truth.json
"""
import json, os
import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, LineChart, Reference

YEARS = ["FY2023", "FY2024", "FY2025", "FY2026E", "FY2027E", "FY2028E"]
# Inputs per year (fictional)
IN = {
    "opening_customers": [420, None, None, None, None, None],   # formula after FY23
    "new_customers":     [310, 460, 640, 880, 1150, 1450],
    "churn_rate":        [0.16, 0.14, 0.12, 0.11, 0.10, 0.09],
    "monthly_arpu":      [4200, 4600, 5050, 5500, 5950, 6400],  # INR / customer / month
    "services_pct":      [0.08, 0.07, 0.06, 0.05, 0.05, 0.04],  # of subscription revenue
    "cogs_pct":          [0.34, 0.31, 0.28, 0.26, 0.24, 0.22],  # of total revenue
    "cac":               [98000, 92000, 86000, 80000, 75000, 70000],  # INR per new customer
    "sm_fixed":          [38, 46, 55, 66, 78, 92],              # INR lakh
    "rd_cost":           [72, 88, 104, 122, 140, 160],          # INR lakh
    "ga_cost":           [34, 40, 47, 54, 62, 71],              # INR lakh
    "da":                [6, 8, 10, 13, 16, 19],                # INR lakh
    "capex":             [11, 14, 17, 21, 25, 29],              # INR lakh
    "wc_pct_change":     [0.06, 0.06, 0.05, 0.05, 0.04, 0.04],  # of revenue increase
    "tax_rate":          [0.25] * 6,
    "opening_cash":      [95, None, None, None, None, None],    # INR lakh, formula after
    "equity_raised":     [400, 350, 300, 150, 0, 0],            # INR lakh
}

def ground_truth():
    g = {k: [] for k in ("opening", "churned", "closing", "avg_cust", "subs_rev",
                         "services", "revenue", "cogs", "gross", "sm", "opex",
                         "ebitda", "ebit", "tax", "pat", "fcf", "cash",
                         "ltv", "ltv_cac", "payback_months")}
    cash = IN["opening_cash"][0]
    for i in range(6):
        opening = IN["opening_customers"][0] if i == 0 else g["closing"][i - 1]
        churned = round(opening * IN["churn_rate"][i])
        closing = opening + IN["new_customers"][i] - churned
        avg = (opening + closing) / 2
        subs = avg * IN["monthly_arpu"][i] * 12 / 100000
        services = subs * IN["services_pct"][i]
        revenue = subs + services
        cogs = revenue * IN["cogs_pct"][i]
        gross = revenue - cogs
        sm = IN["new_customers"][i] * IN["cac"][i] / 100000 + IN["sm_fixed"][i]
        opex = sm + IN["rd_cost"][i] + IN["ga_cost"][i]
        ebitda = gross - opex
        ebit = ebitda - IN["da"][i]
        tax = max(ebit, 0) * IN["tax_rate"][i]
        pat = ebit - tax
        prev_rev = g["revenue"][i - 1] if i else revenue
        fcf = ebitda - tax - IN["capex"][i] - max(revenue - prev_rev, 0) * IN["wc_pct_change"][i]
        cash = cash + fcf + IN["equity_raised"][i]
        annual_gross_per_cust = IN["monthly_arpu"][i] * 12 * (1 - IN["cogs_pct"][i])
        ltv = annual_gross_per_cust / IN["churn_rate"][i]
        for k, v in zip(g, (opening, churned, closing, avg, subs, services, revenue,
                            cogs, gross, sm, opex, ebitda, ebit, tax, pat, fcf, cash,
                            ltv, ltv / IN["cac"][i],
                            IN["cac"][i] / (IN["monthly_arpu"][i] * (1 - IN["cogs_pct"][i])))):
            g[k].append(round(v, 4) if isinstance(v, float) else v)
    return g

NAVY, BLUE, GREY = "1F3864", "DDEBF7", "F2F2F2"
hdr = Font(bold=True, color="FFFFFF"); hdr_fill = PatternFill("solid", fgColor=NAVY)
inp_fill = PatternFill("solid", fgColor=BLUE); bold = Font(bold=True)
thin = Border(bottom=Side(style="thin", color="B0B0B0"))
FMT = {"num": '#,##0', "lakh": '#,##0.0', "pct": '0.0%', "x": '0.00"x"', "inr": '#,##0'}

def sheet(wb, title, first=False):
    ws = wb.active if first else wb.create_sheet()
    ws.title = title
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation, ws.page_setup.fitToWidth = "landscape", 1
    ws.column_dimensions["A"].width = 42
    for c in "BCDEFGH": ws.column_dimensions[c].width = 15
    return ws

def header(ws, row, label):
    ws.cell(row=row, column=1, value=label).font = hdr
    ws.cell(row=row, column=1).fill = hdr_fill
    for i, y in enumerate(YEARS):
        c = ws.cell(row=row, column=2 + i, value=y)
        c.font, c.fill, c.alignment = hdr, hdr_fill, Alignment(horizontal="center")

def put(ws, row, label, values, fmt="lakh", is_input=False, is_bold=False):
    ws.cell(row=row, column=1, value=label).font = bold if is_bold else Font()
    for i, v in enumerate(values):
        c = ws.cell(row=row, column=2 + i, value=v)
        c.number_format = FMT[fmt]; c.border = thin
        if is_input and not (isinstance(v, str) and v.startswith("=")):
            c.fill = inp_fill
        if is_bold: c.font = bold
    return row

def cols(i):  # column letter for year i (0-based) -> B..G
    return get_column_letter(2 + i)

def build(path="saas-financial-model.xlsx"):
    wb = Workbook()
    # ---- Guide
    ws = sheet(wb, "Guide", first=True)
    ws["A1"] = "NovaIQ (fictional) — SaaS-Style Financial Model"; ws["A1"].font = Font(bold=True, size=16, color=NAVY)
    lines = ["", "FY2023-FY2025 actuals, FY2026E-FY2028E projections. Money in INR lakh unless stated.",
             "Blue cells are the only inputs (Assumptions sheet). Every other number is a live formula:",
             "change churn, ARPU, CAC or headcount cost and Revenue, P&L, cash, unit economics and",
             "the Dashboard all move together. Checks sheet must read 7/7 PASS.",
             "", "Tabs: Assumptions (drivers) - Revenue - Costs - P&L_CashFlow - UnitEconomics - Dashboard - Checks.",
             "Scenario use: copy the file, flex churn +/-2pts, ARPU +/-10%, CAC +/-15% and compare",
             "FY2028E revenue, EBITDA margin, closing cash and LTV/CAC on the Dashboard.",
             "All company data is fictional and illustrative; this is a reference implementation, not client work."]
    for i, t in enumerate(lines): ws.cell(row=2 + i, column=1, value=t)
    ws.column_dimensions["A"].width = 110

    # ---- Assumptions (rows fixed; other sheets reference these)
    a = sheet(wb, "Assumptions"); header(a, 1, "Driver (blue = input)")
    put(a, 2, "Opening customers", [IN["opening_customers"][0]] + [f"={cols(i-1)}5" for i in range(1, 6)], "num", True)
    put(a, 3, "New customers", IN["new_customers"], "num", True)
    put(a, 4, "Churn rate (of opening)", IN["churn_rate"], "pct", True)
    put(a, 5, "Closing customers", [f"={c}2+{c}3-ROUND({c}2*{c}4,0)" for c in map(cols, range(6))], "num", is_bold=True)
    put(a, 6, "Average customers", [f"=({c}2+{c}5)/2" for c in map(cols, range(6))], "num")
    put(a, 7, "Monthly ARPU (INR)", IN["monthly_arpu"], "inr", True)
    put(a, 8, "Services (% of subscription revenue)", IN["services_pct"], "pct", True)
    put(a, 9, "COGS (% of total revenue)", IN["cogs_pct"], "pct", True)
    put(a, 10, "CAC per new customer (INR)", IN["cac"], "inr", True)
    put(a, 11, "Sales & marketing fixed (INR lakh)", IN["sm_fixed"], "lakh", True)
    put(a, 12, "R&D cost (INR lakh)", IN["rd_cost"], "lakh", True)
    put(a, 13, "G&A cost (INR lakh)", IN["ga_cost"], "lakh", True)
    put(a, 14, "Depreciation & amortisation (INR lakh)", IN["da"], "lakh", True)
    put(a, 15, "Capex (INR lakh)", IN["capex"], "lakh", True)
    put(a, 16, "Working capital (% of revenue increase)", IN["wc_pct_change"], "pct", True)
    put(a, 17, "Tax rate (on positive EBIT)", IN["tax_rate"], "pct", True)
    put(a, 18, "Opening cash (INR lakh)", [IN["opening_cash"][0]] + [f"='P&L_CashFlow'!{cols(i-1)}17" for i in range(1, 6)], "lakh", True)
    put(a, 19, "Equity raised (INR lakh)", IN["equity_raised"], "lakh", True)

    # ---- Revenue
    r = sheet(wb, "Revenue"); header(r, 1, "Revenue (INR lakh)")
    put(r, 2, "Subscription revenue", [f"=Assumptions!{c}6*Assumptions!{c}7*12/100000" for c in map(cols, range(6))])
    put(r, 3, "Services revenue", [f"={c}2*Assumptions!{c}8" for c in map(cols, range(6))])
    put(r, 4, "Total revenue", [f"={c}2+{c}3" for c in map(cols, range(6))], is_bold=True)
    put(r, 5, "Revenue growth", ["—"] + [f"=IF({cols(i-1)}4=0,0,{cols(i)}4/{cols(i-1)}4-1)" for i in range(1, 6)], "pct")
    put(r, 6, "ARR at year-end (closing cust x ARPU x 12)", [f"=Assumptions!{c}5*Assumptions!{c}7*12/100000" for c in map(cols, range(6))])

    # ---- Costs
    k = sheet(wb, "Costs"); header(k, 1, "Costs (INR lakh)")
    put(k, 2, "COGS (hosting, support, delivery)", [f"=Revenue!{c}4*Assumptions!{c}9" for c in map(cols, range(6))])
    put(k, 3, "Gross profit", [f"=Revenue!{c}4-{c}2" for c in map(cols, range(6))], is_bold=True)
    put(k, 4, "Gross margin", [f"=IF(Revenue!{c}4=0,0,{c}3/Revenue!{c}4)" for c in map(cols, range(6))], "pct")
    put(k, 5, "Sales & marketing (new x CAC + fixed)", [f"=Assumptions!{c}3*Assumptions!{c}10/100000+Assumptions!{c}11" for c in map(cols, range(6))])
    put(k, 6, "R&D", [f"=Assumptions!{c}12" for c in map(cols, range(6))])
    put(k, 7, "G&A", [f"=Assumptions!{c}13" for c in map(cols, range(6))])
    put(k, 8, "Total operating cost", [f"=SUM({c}5:{c}7)" for c in map(cols, range(6))], is_bold=True)

    # ---- P&L + cash flow
    p = sheet(wb, "P&L_CashFlow"); header(p, 1, "P&L and cash flow (INR lakh)")
    put(p, 2, "Total revenue", [f"=Revenue!{c}4" for c in map(cols, range(6))])
    put(p, 3, "Gross profit", [f"=Costs!{c}3" for c in map(cols, range(6))])
    put(p, 4, "Operating cost", [f"=Costs!{c}8" for c in map(cols, range(6))])
    put(p, 5, "EBITDA", [f"={c}3-{c}4" for c in map(cols, range(6))], is_bold=True)
    put(p, 6, "EBITDA margin", [f"=IF({c}2=0,0,{c}5/{c}2)" for c in map(cols, range(6))], "pct")
    put(p, 7, "Depreciation & amortisation", [f"=Assumptions!{c}14" for c in map(cols, range(6))])
    put(p, 8, "EBIT", [f"={c}5-{c}7" for c in map(cols, range(6))], is_bold=True)
    put(p, 9, "Tax", [f"=MAX({c}8,0)*Assumptions!{c}17" for c in map(cols, range(6))])
    put(p, 10, "Profit after tax", [f"={c}8-{c}9" for c in map(cols, range(6))], is_bold=True)
    put(p, 11, "PAT margin", [f"=IF({c}2=0,0,{c}10/{c}2)" for c in map(cols, range(6))], "pct")
    put(p, 12, "Capex", [f"=Assumptions!{c}15" for c in map(cols, range(6))])
    put(p, 13, "Working-capital outflow", [0] + [f"=MAX({cols(i)}2-{cols(i-1)}2,0)*Assumptions!{cols(i)}16" for i in range(1, 6)])
    put(p, 14, "Free cash flow (EBITDA - tax - capex - WC)", [f"={c}5-{c}9-{c}12-{c}13" for c in map(cols, range(6))], is_bold=True)
    put(p, 15, "Opening cash", [f"=Assumptions!{c}18" for c in map(cols, range(6))])
    put(p, 16, "Equity raised", [f"=Assumptions!{c}19" for c in map(cols, range(6))])
    put(p, 17, "Closing cash", [f"={c}15+{c}14+{c}16" for c in map(cols, range(6))], is_bold=True)

    # ---- Unit economics
    u = sheet(wb, "UnitEconomics"); header(u, 1, "Unit economics")
    put(u, 2, "Annual revenue per avg customer (INR)", [f"=Assumptions!{c}7*12" for c in map(cols, range(6))], "inr")
    put(u, 3, "Annual gross profit per customer (INR)", [f"={c}2*(1-Assumptions!{c}9)" for c in map(cols, range(6))], "inr")
    put(u, 4, "CAC (INR)", [f"=Assumptions!{c}10" for c in map(cols, range(6))], "inr")
    put(u, 5, "LTV = annual gross / churn rate (INR)", [f"=IF(Assumptions!{c}4=0,0,{c}3/Assumptions!{c}4)" for c in map(cols, range(6))], "inr", is_bold=True)
    put(u, 6, "LTV / CAC", [f"=IF({c}4=0,0,{c}5/{c}4)" for c in map(cols, range(6))], "x", is_bold=True)
    put(u, 7, "CAC payback (months of gross profit)", [f"=IF(Assumptions!{c}7*(1-Assumptions!{c}9)=0,0,{c}4/(Assumptions!{c}7*(1-Assumptions!{c}9)))" for c in map(cols, range(6))], "lakh")
    put(u, 8, "Net customer growth", [f"=Assumptions!{c}5-Assumptions!{c}2" for c in map(cols, range(6))], "num")
    put(u, 9, "Rule-of-40 proxy (growth% + EBITDA margin%)", ["—"] + [f"=Revenue!{cols(i)}5+'P&L_CashFlow'!{cols(i)}6" for i in range(1, 6)], "pct")

    # ---- Dashboard
    d = sheet(wb, "Dashboard")
    d["A1"] = "Dashboard — FY2025 actual vs FY2028E"; d["A1"].font = Font(bold=True, size=14, color=NAVY)
    for col, t in (("B", "FY2025"), ("C", "FY2028E")):
        c = d[f"{col}2"]; c.value = t; c.font, c.fill = hdr, hdr_fill
    kpis = [("Total revenue (INR lakh)", "Revenue!D4", "Revenue!G4", "lakh"),
            ("ARR at year-end (INR lakh)", "Revenue!D6", "Revenue!G6", "lakh"),
            ("Closing customers", "Assumptions!D5", "Assumptions!G5", "num"),
            ("Gross margin", "Costs!D4", "Costs!G4", "pct"),
            ("EBITDA (INR lakh)", "'P&L_CashFlow'!D5", "'P&L_CashFlow'!G5", "lakh"),
            ("EBITDA margin", "'P&L_CashFlow'!D6", "'P&L_CashFlow'!G6", "pct"),
            ("Profit after tax (INR lakh)", "'P&L_CashFlow'!D10", "'P&L_CashFlow'!G10", "lakh"),
            ("Closing cash (INR lakh)", "'P&L_CashFlow'!D17", "'P&L_CashFlow'!G17", "lakh"),
            ("LTV / CAC", "UnitEconomics!D6", "UnitEconomics!G6", "x"),
            ("CAC payback (months)", "UnitEconomics!D7", "UnitEconomics!G7", "lakh")]
    for i, (label, f25, f28, fmt) in enumerate(kpis):
        row = 3 + i
        d.cell(row=row, column=1, value=label)
        for col, f in ((2, f25), (3, f28)):
            c = d.cell(row=row, column=col, value=f"={f}")
            c.number_format, c.font, c.border = FMT[fmt], bold, thin
    ch = BarChart(); ch.title = "Revenue vs EBITDA (INR lakh)"; ch.style = 10
    ch.add_data(Reference(p, min_col=2, max_col=7, min_row=2), from_rows=True, titles_from_data=False)
    ch.add_data(Reference(p, min_col=2, max_col=7, min_row=5), from_rows=True, titles_from_data=False)
    ch.series[0].title = openpyxl.chart.series.SeriesLabel(v="Revenue")
    ch.series[1].title = openpyxl.chart.series.SeriesLabel(v="EBITDA")
    ch.set_categories(Reference(p, min_col=2, max_col=7, min_row=1))
    d.add_chart(ch, "A14")
    ln = LineChart(); ln.title = "Closing customers"; ln.style = 10
    ln.add_data(Reference(a, min_col=2, max_col=7, min_row=5), from_rows=True, titles_from_data=False)
    ln.series[0].title = openpyxl.chart.series.SeriesLabel(v="Customers")
    ln.set_categories(Reference(a, min_col=2, max_col=7, min_row=1))
    d.add_chart(ln, "A30")

    # ---- Checks
    c = sheet(wb, "Checks"); header(c, 1, "Check")
    checks = [
        ("Customer roll-forward FY28E (open+new-churn=close)",
         '=IF(ABS(Assumptions!G5-(Assumptions!G2+Assumptions!G3-ROUND(Assumptions!G2*Assumptions!G4,0)))<0.01,"PASS","FAIL")'),
        ("Revenue = subscription + services (FY28E)",
         '=IF(ABS(Revenue!G4-(Revenue!G2+Revenue!G3))<0.01,"PASS","FAIL")'),
        ("Gross profit = revenue - COGS (FY28E)",
         '=IF(ABS(Costs!G3-(Revenue!G4-Costs!G2))<0.01,"PASS","FAIL")'),
        ("EBITDA = gross - opex (FY28E)",
         '=IF(ABS(\'P&L_CashFlow\'!G5-(Costs!G3-Costs!G8))<0.01,"PASS","FAIL")'),
        ("Closing cash = opening + FCF + equity (FY28E)",
         '=IF(ABS(\'P&L_CashFlow\'!G17-(\'P&L_CashFlow\'!G15+\'P&L_CashFlow\'!G14+\'P&L_CashFlow\'!G16))<0.01,"PASS","FAIL")'),
        ("LTV/CAC recomputed (FY28E)",
         '=IF(ABS(UnitEconomics!G6-(Assumptions!G7*12*(1-Assumptions!G9)/Assumptions!G4/Assumptions!G10))<0.01,"PASS","FAIL")'),
        ("Dashboard FY28E revenue ties to Revenue sheet",
         '=IF(ABS(Dashboard!C3-Revenue!G4)<0.01,"PASS","FAIL")'),
    ]
    for i, (label, f) in enumerate(checks):
        c.cell(row=2 + i, column=1, value=label)
        cell = c.cell(row=2 + i, column=2, value=f); cell.font = bold
    c.cell(row=10, column=1, value="Checks passed").font = bold
    c.cell(row=10, column=2, value='=COUNTIF(B2:B8,"PASS")&"/7 PASS"').font = bold

    for ws in wb.worksheets:
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.print_title_rows = "1:1"
    wb.active = wb["Dashboard"]
    wb.save(path)
    return path

if __name__ == "__main__":
    here = os.path.dirname(os.path.abspath(__file__))
    out = build(os.path.join(here, "saas-financial-model.xlsx"))
    gt = ground_truth()
    os.makedirs(os.path.join(here, "data"), exist_ok=True)
    with open(os.path.join(here, "data", "ground_truth.json"), "w") as f:
        json.dump({"years": YEARS, **gt}, f, indent=1)
    print("wrote", out)
    print("FY2028E revenue %.1f lakh, EBITDA %.1f, closing cash %.1f, LTV/CAC %.2f"
          % (gt["revenue"][5], gt["ebitda"][5], gt["cash"][5], gt["ltv_cac"][5]))
