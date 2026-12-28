#!/usr/bin/env python3
"""EMI Payment Monitoring pack.

Fictional loan book in, a formula-driven monitoring workbook out:
who is due, who is overdue, what reminder to send, and where the risk sits.
Every downstream figure is a live Excel formula tied to Loan_Book and the
as-of date on Guide. No portal login, no credentials, no message sending:
the Reminder_Queue is the call/WhatsApp worklist a team acts on.
"""
import csv, json, os, random
from datetime import date, timedelta
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
AS_OF = date(2026, 12, 28)
BRANCHES = ["Patna", "Gaya", "Muzaffarpur", "Bhagalpur", "Darbhanga"]
PRODUCTS = ["Micro Enterprise", "Two Wheeler", "Home Improvement", "Agri Allied", "Education"]
FIRST = ["Asha", "Ramesh", "Sunita", "Vikash", "Priya", "Anil", "Kavita", "Manoj",
         "Rekha", "Sanjay", "Pooja", "Rajesh", "Neha", "Arvind", "Shanti"]
LAST = ["Kumar", "Devi", "Singh", "Yadav", "Sharma", "Verma", "Gupta", "Mishra", "Rao", "Das"]

NAVY = "1F3864"; TEAL = "0E7C7B"; LIGHT = "D9E2F3"; GREY = "F2F2F2"
HDR = PatternFill("solid", fgColor=NAVY)
HDRF = Font(bold=True, color="FFFFFF", size=11)
TITLEF = Font(bold=True, color=NAVY, size=16)
SUBF = Font(color="595959", size=11)
KF = Font(bold=True, color="FFFFFF", size=12)
THIN = Border(*[Side(style="thin", color="B4C6E7")] * 4)
INR = '#,##0'; PCT = '0.0%'; DATEF = 'yyyy-mm-dd'


def make_loans():
    rng = random.Random(20261228)
    loans = []
    for i in range(1, 81):
        branch = BRANCHES[i % len(BRANCHES)]
        product = PRODUCTS[(i * 2) % len(PRODUCTS)]
        outstanding = rng.randrange(40, 901) * 1000
        emi = round(outstanding * rng.uniform(0.035, 0.075) / 10) * 10
        # Due dates spread from 45 days overdue to 20 days ahead.
        offset = rng.choice([-42, -35, -28, -21, -14, -9, -6, -3, -1, 0, 1, 2, 3, 3, 5, 5, 7, 7,
                             10, 10, 14, 14, 20, 20, -3, -1, 1, 2])
        due = AS_OF + timedelta(days=offset)
        # Paid-this-cycle: most past-due borrowers paid (some late); a few pay early.
        p_paid = 0.62 if offset < 0 else 0.45 if offset <= 7 else 0.12
        paid = rng.random() < p_paid
        last_pay = due - timedelta(days=rng.randrange(0, 4)) if paid else due - timedelta(days=rng.randrange(28, 75))
        loans.append({
            "loan_id": f"LN{i:04d}",
            "borrower": f"{rng.choice(FIRST)} {rng.choice(LAST)}",
            "branch": branch, "product": product,
            "outstanding": outstanding, "emi": emi,
            "due_date": due.isoformat(), "paid": "Y" if paid else "N",
            "last_payment": last_pay.isoformat(),
        })
    return loans


def ground_truth(loans):
    def dpd(l):
        if l["paid"] == "Y":
            return 0
        return max(0, (AS_OF - date.fromisoformat(l["due_date"])).days)
    def bucket(d):
        return "Current" if d == 0 else "1-30 DPD" if d <= 30 else "31-60 DPD" if d <= 60 else "60+ DPD"
    overdue = [l for l in loans if dpd(l) > 0]
    due7 = [l for l in loans if l["paid"] == "N" and 0 <= (date.fromisoformat(l["due_date"]) - AS_OF).days <= 7]
    gt = {
        "as_of": AS_OF.isoformat(), "loans": len(loans),
        "outstanding": sum(l["outstanding"] for l in loans),
        "emi_total": sum(l["emi"] for l in loans),
        "emi_collected": sum(l["emi"] for l in loans if l["paid"] == "Y"),
        "overdue_count": len(overdue),
        "overdue_emi": sum(l["emi"] for l in overdue),
        "due_next_7_count": len(due7),
        "due_next_7_emi": sum(l["emi"] for l in due7),
        "buckets": {b: sum(1 for l in loans if bucket(dpd(l)) == b)
                    for b in ["Current", "1-30 DPD", "31-60 DPD", "60+ DPD"]},
        "branch_overdue_emi": {b: sum(l["emi"] for l in overdue if l["branch"] == b) for b in BRANCHES},
    }
    gt["demand_raised"] = gt["emi_collected"] + gt["overdue_emi"] + sum(
        l["emi"] for l in loans if l["paid"] == "N" and l["due_date"] == AS_OF.isoformat())
    gt["collection_efficiency"] = round(gt["emi_collected"] / gt["demand_raised"], 6)
    gt["par_emi_share"] = round(gt["overdue_emi"] / gt["emi_total"], 6)
    return gt


def style_header(ws, row, ncols):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = HDR; cell.font = HDRF
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = THIN
    ws.row_dimensions[row].height = 30


def widths(ws, spec):
    for col, w in spec.items():
        ws.column_dimensions[col].width = w


def build(loans, gt):
    wb = Workbook()
    n = len(loans); last = n + 1  # Loan_Book data rows 2..last

    # ---- Guide ----
    g = wb.active; g.title = "Guide"; g.sheet_properties.tabColor = TEAL
    widths(g, {"A": 28, "B": 90})
    g["A1"] = "EMI Payment Monitoring"; g["A1"].font = TITLEF
    g["A2"] = "As-of date (change this one cell and the whole pack moves):"
    g["B2"] = AS_OF; g["B2"].number_format = DATEF; g["B2"].font = Font(bold=True, size=12)
    rows = [
        ("Problem", "EMI due dates live in a portal or a register; reminders go out late, "
                    "overdue accounts are found after the month closes, and nobody can say "
                    "how much EMI is at risk this week."),
        ("How to use", "Paste the current loan book into Loan_Book columns A:I (keep Paid_This_Cycle "
                       "as Y/N). Days_To_Due, DPD, Bucket, Reminder_Action and Amount_At_Risk are "
                       "pre-filled formulas with headroom to row 400. Set the as-of date above."),
        ("Reminder_Queue", "The action worklist, most urgent first: escalations, then overdue, "
                           "then due in 3 days, then due in 7 days. Cells link back to Loan_Book, "
                           "so marking a loan paid removes its amount at risk everywhere. "
                           "Send reminders from your own approved channel; this pack never logs "
                           "into a portal and never sends messages itself."),
        ("By_Branch / By_Bucket", "Live SUMIFS/COUNTIFS summaries: outstanding, EMI due, overdue "
                                  "count and amount, collection efficiency by branch; DPD buckets "
                                  "for portfolio-at-risk reporting."),
        ("Dashboard", "Headline KPIs and two charts for the morning review."),
        ("Checks", "7 integrity checks. Must read 7/7 PASS before the pack is shared."),
        ("Data", "All borrowers, branches and amounts in this demo are fictional. Amounts in INR."),
    ]
    r = 4
    for k, v in rows:
        g.cell(row=r, column=1, value=k).font = Font(bold=True, color=NAVY)
        c = g.cell(row=r, column=2, value=v); c.alignment = Alignment(wrap_text=True, vertical="top")
        g.row_dimensions[r].height = 42; r += 1

    # ---- Loan_Book ----
    ws = wb.create_sheet("Loan_Book"); ws.sheet_properties.tabColor = NAVY
    heads = ["Loan_ID", "Borrower", "Branch", "Product", "Outstanding_INR", "EMI_INR",
             "Due_Date", "Paid_This_Cycle", "Last_Payment", "Days_To_Due", "DPD",
             "Bucket", "Reminder_Action", "Amount_At_Risk_INR"]
    ws.append(heads); style_header(ws, 1, len(heads))
    widths(ws, {"A": 11, "B": 20, "C": 14, "D": 18, "E": 16, "F": 12, "G": 12,
                "H": 14, "I": 13, "J": 12, "K": 8, "L": 12, "M": 24, "N": 17})
    for l in loans:
        ws.append([l["loan_id"], l["borrower"], l["branch"], l["product"], l["outstanding"],
                   l["emi"], date.fromisoformat(l["due_date"]), l["paid"],
                   date.fromisoformat(l["last_payment"])])
    # Formula columns with headroom to row 400.
    for r in range(2, 401):
        ws.cell(row=r, column=10, value=f'=IF($A{r}="","",$G{r}-Guide!$B$2)')
        ws.cell(row=r, column=11, value=f'=IF($A{r}="","",IF($H{r}="Y",0,MAX(0,Guide!$B$2-$G{r})))')
        ws.cell(row=r, column=12, value=f'=IF($A{r}="","",IF($K{r}=0,"Current",IF($K{r}<=30,"1-30 DPD",IF($K{r}<=60,"31-60 DPD","60+ DPD"))))')
        ws.cell(row=r, column=13, value=(
            f'=IF($A{r}="","",IF($H{r}="Y","None - paid",IF($K{r}>30,"Escalate - branch visit",'
            f'IF($K{r}>0,"Call + WhatsApp today",IF($J{r}<=3,"WhatsApp reminder",'
            f'IF($J{r}<=7,"SMS reminder","Monitor"))))))'))
        ws.cell(row=r, column=14, value=f'=IF($A{r}="","",IF($H{r}="Y",0,$F{r}))')
    for r in range(2, last + 1):
        for c in (5, 6, 14):
            ws.cell(row=r, column=c).number_format = INR
        for c in (7, 9):
            ws.cell(row=r, column=c).number_format = DATEF
    ws.auto_filter.ref = f"A1:N{last}"; ws.freeze_panes = "A2"
    ws.conditional_formatting.add(f"K2:K{last}",
        CellIsRule(operator="greaterThan", formula=["30"], fill=PatternFill("solid", fgColor="F8CBAD")))
    ws.conditional_formatting.add(f"M2:M{last}",
        FormulaRule(formula=[f'ISNUMBER(SEARCH("Escalate",$M2))'], fill=PatternFill("solid", fgColor="F8CBAD")))

    LB = "Loan_Book"
    def rng(col): return f"{LB}!${col}$2:${col}${last}"

    # ---- Reminder_Queue (urgency-sorted, cells link to Loan_Book) ----
    def urgency(idx_l):
        i, l = idx_l
        if l["paid"] == "Y":
            return (9, 0)
        d = (AS_OF - date.fromisoformat(l["due_date"])).days
        if d > 30: return (0, -d)
        if d > 0: return (1, -d)
        if -d <= 3: return (2, -d)
        if -d <= 7: return (3, -d)
        return (8, -d)
    queue = [x for x in sorted(enumerate(loans), key=urgency) if urgency(x)[0] <= 3]
    q = wb.create_sheet("Reminder_Queue"); q.sheet_properties.tabColor = "C00000"
    qheads = ["Priority", "Loan_ID", "Borrower", "Branch", "EMI_INR", "Due_Date",
              "DPD", "Reminder_Action", "Message_Draft"]
    q.append(qheads); style_header(q, 1, len(qheads))
    widths(q, {"A": 10, "B": 11, "C": 20, "D": 14, "E": 12, "F": 12, "G": 8, "H": 24, "I": 78})
    for pri, (i, l) in enumerate(queue, start=1):
        src = i + 2; r = pri + 1
        q.cell(row=r, column=1, value=pri)
        for col, scol in [(2, "A"), (3, "B"), (4, "C"), (5, "F"), (6, "G"), (7, "K"), (8, "M")]:
            q.cell(row=r, column=col, value=f"={LB}!{scol}{src}")
        q.cell(row=r, column=9, value=(
            f'="Dear "&{LB}!B{src}&", your EMI of Rs "&TEXT({LB}!F{src},"#,##0")&'
            f'" for loan "&{LB}!A{src}&" is "&IF({LB}!K{src}>0,"overdue by "&{LB}!K{src}&" day(s)",'
            f'"due on "&TEXT({LB}!G{src},"dd-mmm-yyyy"))&". Please pay at the earliest or contact your branch."'))
        q.cell(row=r, column=5).number_format = INR
        q.cell(row=r, column=6).number_format = DATEF
        q.cell(row=r, column=9).alignment = Alignment(wrap_text=True, vertical="top")
        q.row_dimensions[r].height = 30
    q.freeze_panes = "A2"; q.auto_filter.ref = f"A1:I{len(queue)+1}"

    # ---- By_Branch ----
    b = wb.create_sheet("By_Branch"); b.sheet_properties.tabColor = TEAL
    bheads = ["Branch", "Loans", "Outstanding_INR", "EMI_Total_INR", "EMI_Collected_INR",
              "Collection_Efficiency", "Overdue_Count", "Overdue_EMI_INR", "Due_Next_7d_EMI_INR"]
    b.append(bheads); style_header(b, 1, len(bheads))
    widths(b, {"A": 16, "B": 10, "C": 18, "D": 16, "E": 18, "F": 20, "G": 14, "H": 16, "I": 18})
    for j, br in enumerate(BRANCHES):
        r = j + 2
        b.cell(row=r, column=1, value=br)
        b.cell(row=r, column=2, value=f'=COUNTIF({rng("C")},$A{r})')
        b.cell(row=r, column=3, value=f'=SUMIF({rng("C")},$A{r},{rng("E")})')
        b.cell(row=r, column=4, value=f'=SUMIF({rng("C")},$A{r},{rng("F")})')
        b.cell(row=r, column=5, value=f'=SUMIFS({rng("F")},{rng("C")},$A{r},{rng("H")},"Y")')
        b.cell(row=r, column=6, value=f'=IF($D{r}=0,0,$E{r}/$D{r})')
        b.cell(row=r, column=7, value=f'=COUNTIFS({rng("C")},$A{r},{rng("K")},">0")')
        b.cell(row=r, column=8, value=f'=SUMIFS({rng("F")},{rng("C")},$A{r},{rng("K")},">0")')
        b.cell(row=r, column=9, value=f'=SUMIFS({rng("F")},{rng("C")},$A{r},{rng("H")},"N",{rng("J")},">=0",{rng("J")},"<=7")')
    tr = len(BRANCHES) + 2
    b.cell(row=tr, column=1, value="TOTAL").font = Font(bold=True)
    for c in range(2, 10):
        col = get_column_letter(c)
        cell = b.cell(row=tr, column=c,
                      value=f'=IF($D{tr}=0,0,$E{tr}/$D{tr})' if c == 6 else f'=SUM({col}2:{col}{tr-1})')
        cell.font = Font(bold=True); cell.fill = PatternFill("solid", fgColor=LIGHT)
    for r in range(2, tr + 1):
        for c in (3, 4, 5, 8, 9):
            b.cell(row=r, column=c).number_format = INR
        b.cell(row=r, column=6).number_format = PCT
    b.freeze_panes = "A2"

    # ---- By_Bucket ----
    k = wb.create_sheet("By_Bucket"); k.sheet_properties.tabColor = TEAL
    k.append(["Bucket", "Loans", "Outstanding_INR", "EMI_At_Risk_INR", "Share_Of_Loans"])
    style_header(k, 1, 5)
    widths(k, {"A": 16, "B": 10, "C": 18, "D": 18, "E": 16})
    for j, bk in enumerate(["Current", "1-30 DPD", "31-60 DPD", "60+ DPD"]):
        r = j + 2
        k.cell(row=r, column=1, value=bk)
        k.cell(row=r, column=2, value=f'=COUNTIF({rng("L")},$A{r})')
        k.cell(row=r, column=3, value=f'=SUMIF({rng("L")},$A{r},{rng("E")})')
        k.cell(row=r, column=4, value=f'=SUMIF({rng("L")},$A{r},{rng("N")})')
        k.cell(row=r, column=5, value=f'=IF(COUNTA({rng("A")})=0,0,$B{r}/COUNTA({rng("A")}))')
        k.cell(row=r, column=3).number_format = INR
        k.cell(row=r, column=4).number_format = INR
        k.cell(row=r, column=5).number_format = PCT
    k.freeze_panes = "A2"

    # ---- Dashboard ----
    d = wb.create_sheet("Dashboard"); d.sheet_properties.tabColor = "ED7D31"
    widths(d, {"A": 34, "B": 22, "C": 34, "D": 22})
    d["A1"] = "EMI Monitoring — Dashboard"; d["A1"].font = TITLEF
    d["A2"] = "As of"; d["B2"] = "=Guide!B2"; d["B2"].number_format = DATEF
    kpis = [
        ("Total loans", f'=COUNTA({rng("A")})', '#,##0'),
        ("Outstanding (INR)", f'=SUM({rng("E")})', INR),
        ("EMI this cycle (INR)", f'=SUM({rng("F")})', INR),
        ("Demand raised till date (INR)", f'=SUMIF({rng("H")},"Y",{rng("F")})+SUMIF({rng("K")},">0",{rng("F")})+SUMIFS({rng("F")},{rng("H")},"N",{rng("J")},0)', INR),
        ("EMI collected (INR)", f'=SUMIF({rng("H")},"Y",{rng("F")})', INR),
        ("Collection efficiency", f'=IF(B5=0,0,B6/B5)', PCT),
        ("Overdue loans", f'=COUNTIF({rng("K")},">0")', '#,##0'),
        ("Overdue EMI (INR)", f'=SUMIF({rng("K")},">0",{rng("F")})', INR),
        ("Overdue share of EMI", f'=IF(B5=0,0,B9/B5)', PCT),
        ("Due next 7 days — loans", f'=COUNTIFS({rng("H")},"N",{rng("J")},">=0",{rng("J")},"<=7")', '#,##0'),
        ("Due next 7 days — EMI (INR)", f'=SUMIFS({rng("F")},{rng("H")},"N",{rng("J")},">=0",{rng("J")},"<=7")', INR),
        ("Escalations (30+ DPD)", f'=COUNTIF({rng("K")},">30")', '#,##0'),
        ("Reminder queue size", f'=COUNTA(Reminder_Queue!B2:B{len(queue)+1})', '#,##0'),
    ]
    r = 4
    for label, formula, fmt in kpis:
        lc = d.cell(row=r, column=1, value=label)
        lc.font = Font(bold=True, color="FFFFFF"); lc.fill = PatternFill("solid", fgColor=TEAL)
        vc = d.cell(row=r, column=2, value=formula)
        vc.font = Font(bold=True, size=13, color=NAVY); vc.number_format = fmt
        vc.fill = PatternFill("solid", fgColor=LIGHT); vc.border = THIN
        d.row_dimensions[r].height = 22; r += 1
    # KPI rows are 4..16; fix the two ratio formulas to point at real rows.
    d["B9"] = "=IF(B7=0,0,B8/B7)"    # collection efficiency = collected / demand raised
    d["B12"] = "=IF(B6=0,0,B11/B6)"  # overdue share of cycle EMI
    ch1 = BarChart(); ch1.title = "Loans by DPD bucket"; ch1.style = 10
    ch1.add_data(Reference(k, min_col=2, min_row=1, max_row=5), titles_from_data=True)
    ch1.set_categories(Reference(k, min_col=1, min_row=2, max_row=5))
    ch1.height = 7; ch1.width = 13; ch1.legend = None
    d.add_chart(ch1, "A19")
    ch2 = BarChart(); ch2.title = "Overdue EMI by branch (INR)"; ch2.style = 10
    ch2.add_data(Reference(b, min_col=8, min_row=1, max_row=1 + len(BRANCHES)), titles_from_data=True)
    ch2.set_categories(Reference(b, min_col=1, min_row=2, max_row=1 + len(BRANCHES)))
    ch2.height = 7; ch2.width = 13; ch2.legend = None
    d.add_chart(ch2, "A34")

    # ---- Checks ----
    c = wb.create_sheet("Checks"); c.sheet_properties.tabColor = "548235"
    widths(c, {"A": 58, "B": 16, "C": 44})
    c.append(["Check", "Result", "Detail"]); style_header(c, 1, 3)
    checks = [
        ("Loan count ties: Loan_Book = By_Branch total",
         f'=IF(COUNTA({rng("A")})=By_Branch!B{tr},"PASS","FAIL")'),
        ("Outstanding ties: Loan_Book = By_Branch total",
         f'=IF(SUM({rng("E")})=By_Branch!C{tr},"PASS","FAIL")'),
        ("Bucket loan counts sum to loan count",
         f'=IF(SUM(By_Bucket!B2:B5)=COUNTA({rng("A")}),"PASS","FAIL")'),
        ("Collected + at-risk EMI = total EMI",
         f'=IF(SUMIF({rng("H")},"Y",{rng("F")})+SUM({rng("N")})=SUM({rng("F")}),"PASS","FAIL")'),
        ("Overdue EMI ties: Dashboard = By_Branch total",
         f'=IF(Dashboard!B11=By_Branch!H{tr},"PASS","FAIL")'),
        ("No blank Paid_This_Cycle flags",
         f'=IF(COUNTBLANK({rng("H")})=0,"PASS","FAIL")'),
        ("Every overdue loan has a reminder action",
         f'=IF(COUNTIFS({rng("K")},">0",{rng("M")},"None - paid")=0,"PASS","FAIL")'),
    ]
    for j, (label, formula) in enumerate(checks):
        r = j + 2
        c.cell(row=r, column=1, value=label)
        rc = c.cell(row=r, column=2, value=formula)
        rc.font = Font(bold=True); rc.alignment = Alignment(horizontal="center")
    c.cell(row=10, column=1, value="Overall").font = Font(bold=True)
    c.cell(row=10, column=2, value='=COUNTIF(B2:B8,"PASS")&"/7 PASS"').font = Font(bold=True, size=13)
    c.conditional_formatting.add("B2:B8",
        FormulaRule(formula=['$B2="FAIL"'], fill=PatternFill("solid", fgColor="F8CBAD")))

    order = ["Guide", "Dashboard", "Loan_Book", "Reminder_Queue", "By_Branch", "By_Bucket", "Checks"]
    wb._sheets = [wb[s] for s in order]
    wb.active = wb["Dashboard"]
    return wb


def main():
    loans = make_loans(); gt = ground_truth(loans)
    os.makedirs(os.path.join(HERE, "data"), exist_ok=True)
    with open(os.path.join(HERE, "data", "loans.csv"), "w", newline="") as f:
        w = csv.DictWriter(f, fieldnames=list(loans[0])); w.writeheader(); w.writerows(loans)
    with open(os.path.join(HERE, "data", "ground_truth.json"), "w") as f:
        json.dump(gt, f, indent=2)
    out = os.path.join(HERE, "emi-payment-monitoring.xlsx")
    build(loans, gt).save(out)
    print(json.dumps(gt, indent=2)); print("Wrote", out)


if __name__ == "__main__":
    main()
