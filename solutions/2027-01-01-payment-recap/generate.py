#!/usr/bin/env python3
"""Excel Payment Recap - reference implementation.

Fictional payment history. Builds a messy export, cleans it with an audit
trail, then builds a live-formula Excel recap (monthly totals, counts,
averages and client breakdowns) whose figures tie to Python ground truth.
"""
import csv, json, os, random
from collections import Counter, defaultdict
from datetime import date, timedelta

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
random.seed(20270101)

CLIENTS = ["Aarav Traders", "Meera Retail", "Kiran Logistics", "Sana Foods",
           "Rohan Textiles", "Priya Pharma", "Vikram Motors", "Anita Jewels",
           "Dev Constructions", "Isha Electronics", "Nikhil Agro", "Farah Garments"]
ALIASES = {c: [c, c.upper(), " " + c.lower() + " "] for c in CLIENTS}
METHODS = ["UPI", "NEFT", "Cheque", "Card", "Cash"]
METHOD_ALIASES = {"UPI": ["UPI", "upi", "UPI "], "NEFT": ["NEFT", "neft/rtgs"],
                  "Cheque": ["Cheque", "CHQ", "check"], "Card": ["Card", "CARD"],
                  "Cash": ["Cash", "cash"]}
FIELDS = ["payment_date", "client", "method", "amount_inr", "reference"]


def make_clean_rows():
    rows, ref = [], 10001
    d = date(2026, 1, 1)
    while d <= date(2026, 12, 31):
        for _ in range(random.randint(0, 4)):
            client = random.choices(CLIENTS, weights=[14, 12, 10, 9, 9, 8, 8, 7, 7, 6, 5, 5])[0]
            rows.append({
                "payment_date": d.isoformat(), "client": client,
                "method": random.choices(METHODS, weights=[45, 30, 10, 10, 5])[0],
                "amount_inr": round(random.lognormvariate(9.6, 0.75), 2),
                "reference": f"PAY-{ref}"})
            ref += 1
        d += timedelta(days=1)
    return rows


def make_messy(clean):
    messy = []
    for r in clean:
        y, m, dd = r["payment_date"].split("-")
        fmt = random.choice(["iso", "dmy", "mdy"])
        pdate = {"iso": r["payment_date"], "dmy": f"{dd}/{m}/{y}",
                 "mdy": f"{m}-{dd}-{y}"}[fmt]
        messy.append({
            "payment_date": pdate,
            "client": random.choice(ALIASES[r["client"]]),
            "method": random.choice(METHOD_ALIASES[r["method"]]),
            "amount_inr": random.choice([str(r["amount_inr"]),
                                          f"₹{r['amount_inr']:,.2f}",
                                          f"Rs. {r['amount_inr']}"]),
            "reference": r["reference"]})
    # Inject defects: duplicates, blanks, bad dates, non-positive amounts.
    messy += [dict(r) for r in random.sample(messy, 18)]
    for _ in range(6):
        r = dict(random.choice(messy)); r["amount_inr"] = ""; messy.append(r)
    for _ in range(4):
        r = dict(random.choice(messy)); r["payment_date"] = "31/02/2026"; messy.append(r)
    for _ in range(4):
        r = dict(random.choice(messy)); r["amount_inr"] = "-500"; messy.append(r)
    for _ in range(3):
        r = dict(random.choice(messy)); r["client"] = ""; messy.append(r)
    random.shuffle(messy)
    return messy


def parse_date(s):
    s = (s or "").strip()
    for fmt_sep, order in [("-", (0, 1, 2)), ("/", (2, 1, 0)), ("-", (2, 0, 1))]:
        parts = s.split(fmt_sep)
        if len(parts) == 3 and all(p.isdigit() for p in parts):
            try:
                vals = [int(parts[i]) for i in order]
                # ISO is yyyy-mm-dd; dmy is dd/mm/yyyy; mdy is mm-dd-yyyy.
                if len(parts[0]) == 4:
                    return date(int(parts[0]), int(parts[1]), int(parts[2]))
                if fmt_sep == "/":
                    return date(int(parts[2]), int(parts[1]), int(parts[0]))
                return date(int(parts[2]), int(parts[0]), int(parts[1]))
            except ValueError:
                return None
    return None


def clean_rows(messy):
    client_map = {a.strip().lower(): c for c, al in ALIASES.items() for a in al}
    method_map = {a.strip().lower(): m for m, al in METHOD_ALIASES.items() for a in al}
    clean, rejects, seen = [], [], set()
    for r in messy:
        key = (r["reference"], r["payment_date"], r["client"].strip().lower(),
               r["amount_inr"])
        reason = None
        amt_raw = (r["amount_inr"] or "").replace("₹", "").replace("Rs.", "") \
            .replace(",", "").strip()
        pdate = parse_date(r["payment_date"])
        client = client_map.get(r["client"].strip().lower())
        method = method_map.get(r["method"].strip().lower())
        try:
            amount = float(amt_raw) if amt_raw else None
        except ValueError:
            amount = None
        if key in seen:
            reason = "duplicate row"
        elif not r["client"].strip() or client is None:
            reason = "missing/unknown client"
        elif pdate is None:
            reason = "invalid payment date"
        elif amount is None:
            reason = "missing amount"
        elif amount <= 0:
            reason = "non-positive amount"
        elif method is None:
            reason = "unknown method"
        seen.add(key)
        if reason:
            rejects.append({**r, "reject_reason": reason})
        else:
            clean.append({"payment_date": pdate.isoformat(), "client": client,
                          "method": method, "amount_inr": round(amount, 2),
                          "reference": r["reference"]})
    clean.sort(key=lambda r: (r["payment_date"], r["reference"]))
    return clean, rejects


def ground_truth(clean, messy, rejects):
    total = round(sum(r["amount_inr"] for r in clean), 2)
    by_month, by_client, by_method = defaultdict(float), defaultdict(float), defaultdict(float)
    for r in clean:
        by_month[r["payment_date"][:7]] += r["amount_inr"]
        by_client[r["client"]] += r["amount_inr"]
        by_method[r["method"]] += r["amount_inr"]
    top_client = max(by_client, key=by_client.get)
    best_month = max(by_month, key=by_month.get)
    return {
        "messy_rows": len(messy), "clean_rows": len(clean),
        "reject_rows": len(rejects),
        "reject_reasons": dict(Counter(r["reject_reason"] for r in rejects)),
        "total_collected_inr": total,
        "payment_count": len(clean),
        "average_payment_inr": round(total / len(clean), 2),
        "largest_payment_inr": max(r["amount_inr"] for r in clean),
        "top_client": top_client, "top_client_inr": round(by_client[top_client], 2),
        "best_month": best_month, "best_month_inr": round(by_month[best_month], 2),
        "by_month_inr": {k: round(v, 2) for k, v in sorted(by_month.items())},
        "by_client_inr": {k: round(v, 2) for k, v in sorted(by_client.items())},
        "by_method_inr": {k: round(v, 2) for k, v in sorted(by_method.items())},
    }


NAVY, TEAL, LIGHT = "1F3864", "0E7C7B", "D9E2F3"
TITLE = Font(bold=True, size=14, color=NAVY)
HEAD = Font(bold=True, color="FFFFFF")
HEAD_FILL = PatternFill("solid", fgColor=NAVY)
MONEY = '#,##0.00'


def style_header(ws, row, ncols):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.font, cell.fill = HEAD, HEAD_FILL
        cell.alignment = Alignment(horizontal="center")


def build_workbook(clean, rejects, gt, path):
    wb = Workbook()
    n = len(clean)
    last = n + 1            # last data row on Payments (header row 1)
    headroom = last + 300   # formula headroom for appended payments

    ws = wb.active; ws.title = "Guide"
    ws["A1"] = "Excel Payment Recap"; ws["A1"].font = TITLE
    guide = [
        "Purpose: monthly payment recap - totals, counts, averages and client breakdowns.",
        "Data: fictional 2026 payment history, cleaned from a messy export (see Rejects_Log).",
        "Refresh: paste new cleaned payments into Payments columns A:E; Month (F) is a formula",
        "with 300 rows of headroom, and every summary uses SUMIFS/COUNTIFS/AVERAGEIFS.",
        "Sheets: Dashboard | Payments | Monthly_Recap | By_Client | By_Method | Rejects_Log | Checks",
    ]
    for i, line in enumerate(guide, start=3):
        ws.cell(row=i, column=1, value=line)
    ws.column_dimensions["A"].width = 110

    ws = wb.create_sheet("Payments")
    ws.append(["Payment Date", "Client", "Method", "Amount (INR)", "Reference", "Month"])
    style_header(ws, 1, 6)
    for r in clean:
        y, m, d = (int(x) for x in r["payment_date"].split("-"))
        ws.append([date(y, m, d), r["client"], r["method"], r["amount_inr"],
                   r["reference"], None])
    for row in range(2, headroom + 1):
        ws.cell(row=row, column=6,
                value=f'=IF(A{row}="","",TEXT(A{row},"yyyy-mm"))')
        ws.cell(row=row, column=1).number_format = "yyyy-mm-dd"
        ws.cell(row=row, column=4).number_format = MONEY
    for col, w in zip("ABCDEF", [14, 22, 12, 16, 14, 10]):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"; ws.auto_filter.ref = f"A1:F{last}"

    months = sorted(gt["by_month_inr"])
    ws = wb.create_sheet("Monthly_Recap")
    ws.append(["Month", "Payments", "Total (INR)", "Average (INR)", "Share %"])
    style_header(ws, 1, 5)
    for i, mo in enumerate(months, start=2):
        ws.cell(row=i, column=1, value=mo)
        ws.cell(row=i, column=2, value=f'=COUNTIF(Payments!$F$2:$F${headroom},$A{i})')
        ws.cell(row=i, column=3, value=f'=SUMIF(Payments!$F$2:$F${headroom},$A{i},Payments!$D$2:$D${headroom})')
        ws.cell(row=i, column=4, value=f'=IF(B{i}=0,0,C{i}/B{i})')
        ws.cell(row=i, column=5, value=f'=IF(SUM($C$2:$C${1+len(months)})=0,0,C{i}/SUM($C$2:$C${1+len(months)}))')
        ws.cell(row=i, column=3).number_format = MONEY
        ws.cell(row=i, column=4).number_format = MONEY
        ws.cell(row=i, column=5).number_format = '0.0%'
    for col, w in zip("ABCDE", [12, 12, 18, 18, 10]):
        ws.column_dimensions[col].width = w

    for title, key, col in [("By_Client", "by_client_inr", "B"),
                            ("By_Method", "by_method_inr", "C")]:
        ws = wb.create_sheet(title)
        label = "Client" if title == "By_Client" else "Method"
        ws.append([label, "Payments", "Total (INR)", "Average (INR)", "Share %"])
        style_header(ws, 1, 5)
        names = sorted(gt[key], key=lambda k: -gt[key][k])
        for i, name in enumerate(names, start=2):
            ws.cell(row=i, column=1, value=name)
            ws.cell(row=i, column=2, value=f'=COUNTIF(Payments!${col}$2:${col}${headroom},$A{i})')
            ws.cell(row=i, column=3, value=f'=SUMIF(Payments!${col}$2:${col}${headroom},$A{i},Payments!$D$2:$D${headroom})')
            ws.cell(row=i, column=4, value=f'=IF(B{i}=0,0,C{i}/B{i})')
            ws.cell(row=i, column=5, value=f'=IF(SUM($C$2:$C${1+len(names)})=0,0,C{i}/SUM($C$2:$C${1+len(names)}))')
            ws.cell(row=i, column=3).number_format = MONEY
            ws.cell(row=i, column=4).number_format = MONEY
            ws.cell(row=i, column=5).number_format = '0.0%'
        for c, w in zip("ABCDE", [24, 12, 18, 18, 10]):
            ws.column_dimensions[c].width = w

    ws = wb.create_sheet("Rejects_Log")
    ws.append(["Payment Date (raw)", "Client (raw)", "Method (raw)",
               "Amount (raw)", "Reference", "Reject Reason"])
    style_header(ws, 1, 6)
    for r in rejects:
        ws.append([r["payment_date"], r["client"], r["method"], r["amount_inr"],
                   r["reference"], r["reject_reason"]])
    for c, w in zip("ABCDEF", [18, 24, 14, 18, 14, 26]):
        ws.column_dimensions[c].width = w
    ws.freeze_panes = "A2"

    ws = wb.create_sheet("Dashboard", 1)
    ws["A1"] = "Payment Recap Dashboard - 2026"; ws["A1"].font = TITLE
    kpis = [
        ("Total collected (INR)", f"=SUM(Payments!D2:D{headroom})", MONEY),
        ("Payments", f"=COUNTA(Payments!E2:E{headroom})", '#,##0'),
        ("Average payment (INR)", f"=IF(B4=0,0,B3/B4)", MONEY),
        ("Largest payment (INR)", f"=MAX(Payments!D2:D{headroom})", MONEY),
        ("Active clients", f"=COUNTA(By_Client!A2:A{1+len(gt['by_client_inr'])})", '#,##0'),
        ("Best month", f'=INDEX(Monthly_Recap!A2:A{1+len(months)},MATCH(MAX(Monthly_Recap!C2:C{1+len(months)}),Monthly_Recap!C2:C{1+len(months)},0))', '@'),
        ("Best month total (INR)", f"=MAX(Monthly_Recap!C2:C{1+len(months)})", MONEY),
        ("Top client", "=By_Client!A2", '@'),
        ("Top client total (INR)", "=By_Client!C2", MONEY),
        ("Rejected rows (audit)", f"=COUNTA(Rejects_Log!F2:F{1+len(rejects)})", '#,##0'),
    ]
    for i, (label, formula, fmt) in enumerate(kpis, start=3):
        ws.cell(row=i, column=1, value=label).font = Font(bold=True, color=NAVY)
        c = ws.cell(row=i, column=2, value=formula); c.number_format = fmt
        ws.cell(row=i, column=1).fill = PatternFill("solid", fgColor=LIGHT)
    ws.column_dimensions["A"].width = 28; ws.column_dimensions["B"].width = 22
    chart = BarChart(); chart.title = "Collected by month (INR)"; chart.legend = None
    chart.add_data(Reference(wb["Monthly_Recap"], min_col=3, min_row=1,
                             max_row=1 + len(months)), titles_from_data=True)
    chart.set_categories(Reference(wb["Monthly_Recap"], min_col=1, min_row=2,
                                   max_row=1 + len(months)))
    chart.width, chart.height = 18, 8
    ws.add_chart(chart, "A14")
    chart2 = BarChart(); chart2.type = "col"; chart2.title = "Collected by client (INR)"
    chart2.legend = None
    chart2.add_data(Reference(wb["By_Client"], min_col=3, min_row=1,
                              max_row=1 + len(gt["by_client_inr"])), titles_from_data=True)
    chart2.set_categories(Reference(wb["By_Client"], min_col=1, min_row=2,
                                    max_row=1 + len(gt["by_client_inr"])))
    chart2.width, chart2.height = 18, 8
    ws.add_chart(chart2, "A31")

    ws = wb.create_sheet("Checks")
    ws.append(["Check", "Expected", "Actual (formula)", "Result"])
    style_header(ws, 1, 4)
    checks = [
        ("Clean + rejects = messy rows", gt["messy_rows"],
         f"=COUNTA(Payments!E2:E{headroom})+COUNTA(Rejects_Log!F2:F{1+len(rejects)})"),
        ("Dashboard total = Monthly_Recap total", round(gt["total_collected_inr"], 2),
         f"=ROUND(SUM(Monthly_Recap!C2:C{1+len(months)}),2)"),
        ("Dashboard total = By_Client total", round(gt["total_collected_inr"], 2),
         f"=ROUND(SUM(By_Client!C2:C{1+len(gt['by_client_inr'])}),2)"),
        ("Dashboard total = By_Method total", round(gt["total_collected_inr"], 2),
         f"=ROUND(SUM(By_Method!C2:C{1+len(gt['by_method_inr'])}),2)"),
        ("Payment count", gt["payment_count"],
         f"=SUM(Monthly_Recap!B2:B{1+len(months)})"),
        ("Average payment (INR)", gt["average_payment_inr"],
         "=ROUND(Dashboard!B5,2)"),
        ("Largest payment (INR)", gt["largest_payment_inr"],
         "=ROUND(Dashboard!B6,2)"),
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
    clean0 = make_clean_rows()
    messy = make_messy(clean0)
    clean, rejects = clean_rows(messy)
    gt = ground_truth(clean, messy, rejects)
    os.makedirs(os.path.join(HERE, "data"), exist_ok=True)
    with open(os.path.join(HERE, "data", "messy_payments.csv"), "w", newline="") as f:
        w = csv.DictWriter(f, fieldnames=FIELDS); w.writeheader(); w.writerows(messy)
    with open(os.path.join(HERE, "data", "ground_truth.json"), "w") as f:
        json.dump(gt, f, indent=2)
    build_workbook(clean, rejects, gt, os.path.join(HERE, "payment-recap.xlsx"))
    print(json.dumps(gt, indent=2))


if __name__ == "__main__":
    main()
