#!/usr/bin/env python3
"""Fixed-Rate Loan Amortisation Pack - reference implementation.

Fictional loan book. Builds a live-formula Excel workbook: EMI per loan,
full instalment-by-instalment amortisation schedule (opening, interest,
principal, closing), monthly portfolio cash flow, product/branch
breakdowns and integrity checks that tie to Python ground truth.
"""
import csv, json, os, random
from decimal import Decimal, ROUND_HALF_UP

def r2(x):
    return float(Decimal(str(x)).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP))
from collections import defaultdict
from datetime import date

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Font, PatternFill

HERE = os.path.dirname(os.path.abspath(__file__))
random.seed(20270102)

BRANCHES = ["Patna", "Gaya", "Muzaffarpur", "Bhagalpur", "Darbhanga"]
PRODUCTS = {  # product: (rate range %, tenure choices, principal range INR)
    "Micro Enterprise": ((13.5, 16.5), [24, 36, 48], (200000, 1500000)),
    "Vehicle": ((9.5, 12.5), [36, 48, 60], (300000, 2000000)),
    "Home Improvement": ((10.0, 13.0), [36, 60, 84], (500000, 3000000)),
    "Education": ((11.0, 14.0), [24, 36, 60], (100000, 1000000)),
    "Personal": ((14.0, 18.0), [12, 24, 36], (50000, 600000)),
}


def make_loans(n=60):
    loans = []
    products = list(PRODUCTS)
    for i in range(1, n + 1):
        product = products[(i - 1) % len(products)]
        (rlo, rhi), tenures, (plo, phi) = PRODUCTS[product]
        loans.append({
            "loan_id": f"LN-{1000 + i}",
            "branch": BRANCHES[(i - 1) % len(BRANCHES)],
            "product": product,
            "principal_inr": round(random.uniform(plo, phi) / 1000) * 1000,
            "annual_rate_pct": round(random.uniform(rlo, rhi), 2),
            "tenure_months": random.choice(tenures),
            "start_date": date(2026, random.randint(1, 12), 5).isoformat(),
        })
    return loans


def emi(principal, annual_rate_pct, months):
    r = annual_rate_pct / 1200
    if r == 0:
        return r2(principal / months)
    return r2(principal * r * (1 + r) ** months / ((1 + r) ** months - 1))


def schedule_rows(loans):
    """Python ground-truth schedule, same rounding rules as the workbook."""
    rows = []
    for ln in loans:
        e = emi(ln["principal_inr"], ln["annual_rate_pct"], ln["tenure_months"])
        opening = float(ln["principal_inr"])
        y, m, d = (int(x) for x in ln["start_date"].split("-"))
        for k in range(1, ln["tenure_months"] + 1):
            interest = r2(Decimal(str(opening)) * Decimal(str(ln["annual_rate_pct"])) / 1200)
            principal_paid = (opening if k == ln["tenure_months"]
                              else min(r2(e - interest), opening))
            payment = round(interest + principal_paid, 2)
            closing = round(opening - principal_paid, 2)
            due_m = m + k
            due = date(y + (due_m - 1) // 12, (due_m - 1) % 12 + 1, d)
            rows.append({"loan_id": ln["loan_id"], "instalment": k,
                         "due_date": due.isoformat(), "opening": opening,
                         "payment": payment, "interest": interest,
                         "principal_paid": principal_paid, "closing": closing})
            opening = closing
    return rows


def ground_truth(loans, sched):
    by_product, by_branch, by_month = defaultdict(float), defaultdict(float), defaultdict(float)
    for ln in loans:
        by_product[ln["product"]] += ln["principal_inr"]
        by_branch[ln["branch"]] += ln["principal_inr"]
    for r in sched:
        by_month[r["due_date"][:7]] += r["payment"]
    total_principal = round(sum(l["principal_inr"] for l in loans), 2)
    return {
        "loan_count": len(loans),
        "schedule_rows": len(sched),
        "total_principal_inr": total_principal,
        "total_emi_inr": round(sum(emi(l["principal_inr"], l["annual_rate_pct"],
                                       l["tenure_months"]) for l in loans), 2),
        "total_interest_inr": round(sum(r["interest"] for r in sched), 2),
        "total_payable_inr": round(sum(r["payment"] for r in sched), 2),
        "weighted_avg_rate_pct": round(
            sum(l["principal_inr"] * l["annual_rate_pct"] for l in loans)
            / total_principal, 2),
        "avg_tenure_months": round(
            sum(l["tenure_months"] for l in loans) / len(loans), 2),
        "final_closing_total_inr": round(sum(
            r["closing"] for r in sched
            if r["instalment"] == next(l["tenure_months"] for l in loans
                                       if l["loan_id"] == r["loan_id"])), 2),
        "by_product_principal_inr": {k: round(v, 2) for k, v in sorted(by_product.items())},
        "by_branch_principal_inr": {k: round(v, 2) for k, v in sorted(by_branch.items())},
        "by_month_cashflow_inr": {k: round(v, 2) for k, v in sorted(by_month.items())},
    }


NAVY, LIGHT = "1F3864", "D9E2F3"
TITLE = Font(bold=True, size=14, color=NAVY)
HEAD = Font(bold=True, color="FFFFFF")
HEAD_FILL = PatternFill("solid", fgColor=NAVY)
MONEY = '#,##0.00'


def style_header(ws, row, ncols):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.font, cell.fill = HEAD, HEAD_FILL
        cell.alignment = Alignment(horizontal="center")


def build_workbook(loans, sched, gt, path):
    wb = Workbook()
    nl, ns = len(loans), len(sched)
    loan_last, sched_last = nl + 1, ns + 1

    ws = wb.active; ws.title = "Guide"
    ws["A1"] = "Fixed-Rate Loan Amortisation Pack"; ws["A1"].font = TITLE
    guide = [
        "Purpose: fixed-rate EMI and full amortisation schedule for a loan book,",
        "with monthly portfolio cash flow and product/branch breakdowns.",
        "Data: fictional 60-loan book (5 branches, 5 products). Edit blue inputs",
        "on Loans (principal, rate, tenure, start); EMI and every schedule figure",
        "is a live formula - interest on opening balance, principal = EMI - interest,",
        "final instalment capped at the outstanding balance so closing reaches zero.",
        "Sheets: Dashboard | Loans | Schedule | Monthly_Cashflow | By_Product | By_Branch | Checks",
    ]
    for i, line in enumerate(guide, start=3):
        ws.cell(row=i, column=1, value=line)
    ws.column_dimensions["A"].width = 100

    ws = wb.create_sheet("Loans")
    ws.append(["Loan ID", "Branch", "Product", "Principal (INR)",
               "Annual Rate %", "Tenure (months)", "Start Date", "EMI (INR)",
               "Total Interest (INR)", "Total Payable (INR)"])
    style_header(ws, 1, 10)
    for ln in loans:
        y, m, d = (int(x) for x in ln["start_date"].split("-"))
        ws.append([ln["loan_id"], ln["branch"], ln["product"],
                   ln["principal_inr"], ln["annual_rate_pct"],
                   ln["tenure_months"], date(y, m, d), None, None, None])
    for row in range(2, loan_last + 1):
        ws.cell(row=row, column=8, value=(
            f'=ROUND(IF(E{row}=0,D{row}/F{row},'
            f'D{row}*(E{row}/1200)*(1+E{row}/1200)^F{row}'
            f'/((1+E{row}/1200)^F{row}-1)),2)'))
        ws.cell(row=row, column=9, value=(
            f'=ROUND(SUMIF(Schedule!$A$2:$A${sched_last},$A{row},'
            f'Schedule!$F$2:$F${sched_last}),2)'))
        ws.cell(row=row, column=10, value=f'=ROUND(D{row}+I{row},2)')
        ws.cell(row=row, column=7).number_format = "yyyy-mm-dd"
        for col in (4, 8, 9, 10):
            ws.cell(row=row, column=col).number_format = MONEY
        ws.cell(row=row, column=5).number_format = '0.00'
    for col, w in zip("ABCDEFGHIJ", [11, 14, 18, 16, 13, 15, 12, 14, 18, 18]):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"; ws.auto_filter.ref = f"A1:J{loan_last}"

    ws = wb.create_sheet("Schedule")
    ws.append(["Loan ID", "Instalment", "Due Date", "Opening (INR)",
               "Payment (INR)", "Interest (INR)", "Principal (INR)",
               "Closing (INR)"])
    style_header(ws, 1, 8)
    for r in sched:
        ws.append([r["loan_id"], r["instalment"], None, None, None, None,
                   None, None])
    for i, r in enumerate(sched, start=2):
        ws.cell(row=i, column=3, value=(
            f'=EDATE(VLOOKUP($A{i},Loans!$A$2:$G${loan_last},7,FALSE),$B{i})'))
        if r["instalment"] == 1:
            ws.cell(row=i, column=4, value=(
                f'=VLOOKUP($A{i},Loans!$A$2:$D${loan_last},4,FALSE)'))
        else:
            ws.cell(row=i, column=4, value=f'=H{i-1}')
        ws.cell(row=i, column=6, value=(
            f'=ROUND(D{i}*VLOOKUP($A{i},Loans!$A$2:$E${loan_last},5,FALSE)/1200,2)'))
        ws.cell(row=i, column=7, value=(
            f'=IF($B{i}=VLOOKUP($A{i},Loans!$A$2:$F${loan_last},6,FALSE),D{i},'
            f'MIN(ROUND(VLOOKUP($A{i},Loans!$A$2:$H${loan_last},8,FALSE)-F{i},2),D{i}))'))
        ws.cell(row=i, column=5, value=f'=ROUND(F{i}+G{i},2)')
        ws.cell(row=i, column=8, value=f'=ROUND(D{i}-G{i},2)')
        ws.cell(row=i, column=3).number_format = "yyyy-mm-dd"
        for col in (4, 5, 6, 7, 8):
            ws.cell(row=i, column=col).number_format = MONEY
    for col, w in zip("ABCDEFGH", [11, 12, 12, 16, 15, 15, 16, 16]):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"; ws.auto_filter.ref = f"A1:H{sched_last}"

    months = sorted(gt["by_month_cashflow_inr"])
    ws = wb.create_sheet("Monthly_Cashflow")
    ws.append(["Month", "Instalments Due", "Cash Inflow (INR)",
               "Interest (INR)", "Principal (INR)"])
    style_header(ws, 1, 5)
    for i, mo in enumerate(months, start=2):
        y, m = int(mo[:4]), int(mo[5:7])
        ws.cell(row=i, column=1, value=date(y, m, 1)).number_format = "yyyy-mm"
        lo, hi = f'DATE({y},{m},1)', f'DATE({y + (m == 12)},{m % 12 + 1},1)'
        rng = f'Schedule!$C$2:$C${sched_last}'
        ws.cell(row=i, column=2, value=f'=COUNTIFS({rng},">="&{lo},{rng},"<"&{hi})')
        for col, scol in ((3, "E"), (4, "F"), (5, "G")):
            ws.cell(row=i, column=col, value=(
                f'=ROUND(SUMIFS(Schedule!${scol}$2:${scol}${sched_last},'
                f'{rng},">="&{lo},{rng},"<"&{hi}),2)'))
            ws.cell(row=i, column=col).number_format = MONEY
    for col, w in zip("ABCDE", [12, 16, 18, 16, 16]):
        ws.column_dimensions[col].width = w

    for title, key, col in [("By_Product", "by_product_principal_inr", "C"),
                            ("By_Branch", "by_branch_principal_inr", "B")]:
        ws = wb.create_sheet(title)
        ws.append([title[3:], "Loans", "Principal (INR)", "EMI (INR)",
                   "Share %"])
        style_header(ws, 1, 5)
        names = sorted(gt[key], key=lambda k: -gt[key][k])
        for i, name in enumerate(names, start=2):
            ws.cell(row=i, column=1, value=name)
            ws.cell(row=i, column=2, value=(
                f'=COUNTIF(Loans!${col}$2:${col}${loan_last},$A{i})'))
            ws.cell(row=i, column=3, value=(
                f'=SUMIF(Loans!${col}$2:${col}${loan_last},$A{i},'
                f'Loans!$D$2:$D${loan_last})'))
            ws.cell(row=i, column=4, value=(
                f'=ROUND(SUMIF(Loans!${col}$2:${col}${loan_last},$A{i},'
                f'Loans!$H$2:$H${loan_last}),2)'))
            ws.cell(row=i, column=5, value=(
                f'=IF(SUM($C$2:$C${1+len(names)})=0,0,'
                f'C{i}/SUM($C$2:$C${1+len(names)}))'))
            ws.cell(row=i, column=3).number_format = MONEY
            ws.cell(row=i, column=4).number_format = MONEY
            ws.cell(row=i, column=5).number_format = '0.0%'
        for c, w in zip("ABCDE", [20, 10, 18, 16, 10]):
            ws.column_dimensions[c].width = w

    ws = wb.create_sheet("Dashboard", 1)
    ws["A1"] = "Loan Book Dashboard"; ws["A1"].font = TITLE
    kpis = [
        ("Loans", f"=COUNTA(Loans!A2:A{loan_last})", '#,##0'),
        ("Total principal (INR)", f"=SUM(Loans!D2:D{loan_last})", MONEY),
        ("Weighted avg rate %",
         f"=ROUND(SUMPRODUCT(Loans!D2:D{loan_last},Loans!E2:E{loan_last})/B4,2)", '0.00'),
        ("Average tenure (months)", f"=ROUND(AVERAGE(Loans!F2:F{loan_last}),2)", '0.00'),
        ("Total monthly EMI (INR)", f"=ROUND(SUM(Loans!H2:H{loan_last}),2)", MONEY),
        ("Total interest (INR)", f"=ROUND(SUM(Schedule!F2:F{sched_last}),2)", MONEY),
        ("Total payable (INR)", f"=ROUND(SUM(Schedule!E2:E{sched_last}),2)", MONEY),
        ("Schedule instalments", f"=COUNTA(Schedule!A2:A{sched_last})", '#,##0'),
        ("Peak cash-flow month",
         f"=TEXT(INDEX(Monthly_Cashflow!A2:A{1+len(months)},"
         f"MATCH(MAX(Monthly_Cashflow!C2:C{1+len(months)}),"
         f"Monthly_Cashflow!C2:C{1+len(months)},0)),\"yyyy-mm\")", '@'),
        ("Peak month inflow (INR)", f"=MAX(Monthly_Cashflow!C2:C{1+len(months)})", MONEY),
    ]
    for i, (label, formula, fmt) in enumerate(kpis, start=3):
        ws.cell(row=i, column=1, value=label).font = Font(bold=True, color=NAVY)
        ws.cell(row=i, column=1).fill = PatternFill("solid", fgColor=LIGHT)
        c = ws.cell(row=i, column=2, value=formula); c.number_format = fmt
    ws.column_dimensions["A"].width = 28; ws.column_dimensions["B"].width = 22
    chart = BarChart(); chart.title = "Principal by product (INR)"; chart.legend = None
    chart.add_data(Reference(wb["By_Product"], min_col=3, min_row=1,
                             max_row=1 + len(gt["by_product_principal_inr"])),
                   titles_from_data=True)
    chart.set_categories(Reference(wb["By_Product"], min_col=1, min_row=2,
                                   max_row=1 + len(gt["by_product_principal_inr"])))
    chart.width, chart.height = 18, 8
    ws.add_chart(chart, "A14")
    chart2 = BarChart(); chart2.title = "Monthly cash inflow (INR)"; chart2.legend = None
    chart2.add_data(Reference(wb["Monthly_Cashflow"], min_col=3, min_row=1,
                              max_row=1 + len(months)), titles_from_data=True)
    chart2.set_categories(Reference(wb["Monthly_Cashflow"], min_col=1, min_row=2,
                                    max_row=1 + len(months)))
    chart2.width, chart2.height = 18, 8
    ws.add_chart(chart2, "A31")

    ws = wb.create_sheet("Checks")
    ws.append(["Check", "Expected", "Actual (formula)", "Result"])
    style_header(ws, 1, 4)
    checks = [
        ("Schedule principal = loan principal", gt["total_principal_inr"],
         f"=ROUND(SUM(Schedule!G2:G{sched_last}),2)"),
        ("Total payable = principal + interest", gt["total_payable_inr"],
         "=ROUND(Dashboard!B4+Dashboard!B8,2)"),
        ("Monthly cash flow = total payable", gt["total_payable_inr"],
         f"=ROUND(SUM(Monthly_Cashflow!C2:C{1+len(months)}),2)"),
        ("By_Product principal = total", gt["total_principal_inr"],
         f"=ROUND(SUM(By_Product!C2:C{1+len(gt['by_product_principal_inr'])}),2)"),
        ("By_Branch principal = total", gt["total_principal_inr"],
         f"=ROUND(SUM(By_Branch!C2:C{1+len(gt['by_branch_principal_inr'])}),2)"),
        ("Schedule rows = sum of tenures", gt["schedule_rows"],
         f"=SUM(Loans!F2:F{loan_last})"),
        ("Total interest (INR)", gt["total_interest_inr"],
         f"=ROUND(SUM(Loans!I2:I{loan_last}),2)"),
    ]
    for i, (name, expected, formula) in enumerate(checks, start=2):
        ws.cell(row=i, column=1, value=name)
        ws.cell(row=i, column=2, value=expected)
        ws.cell(row=i, column=3, value=formula)
        ws.cell(row=i, column=4,
                value=f'=IF(ABS(B{i}-C{i})<0.01,"PASS","FAIL")')
    for c, w in zip("ABCD", [42, 18, 20, 10]):
        ws.column_dimensions[c].width = w

    wb.save(path)


def main():
    loans = make_loans()
    sched = schedule_rows(loans)
    gt = ground_truth(loans, sched)
    os.makedirs(os.path.join(HERE, "data"), exist_ok=True)
    with open(os.path.join(HERE, "data", "loans.csv"), "w", newline="") as f:
        w = csv.DictWriter(f, fieldnames=list(loans[0])); w.writeheader()
        w.writerows(loans)
    with open(os.path.join(HERE, "data", "ground_truth.json"), "w") as f:
        json.dump(gt, f, indent=2)
    build_workbook(loans, sched, gt, os.path.join(HERE, "loan-amortisation.xlsx"))
    print(json.dumps({k: v for k, v in gt.items()
                      if not k.startswith("by_")}, indent=2))


if __name__ == "__main__":
    main()
