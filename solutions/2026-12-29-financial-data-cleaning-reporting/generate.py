#!/usr/bin/env python3
"""Financial Data Cleaning & Reporting Pack.

Takes a messy fictional finance export (mixed date formats, inconsistent
category casing, currency symbols/commas in amounts, exact duplicates,
blank amounts, reversal rows) and produces:
  data/messy_finance_export.csv  - the dirty input, as a client would send it
  data/clean_transactions.csv    - cleaned, de-duplicated, categorised rows
  data/ground_truth.json         - independently computed totals
  financial-reporting-pack.xlsx  - Dashboard / Clean_Data / Monthly_PL /
                                   By_Category / Rejects_Log / Checks
Every dashboard figure is a live Excel formula over Clean_Data, so pasting
in a new month's cleaned rows updates the whole pack.
"""
import csv, json, os, random, re
from collections import defaultdict
from datetime import date, timedelta

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
random.seed(20261229)

CATEGORIES = {  # canonical: (type, monthly base INR, aliases seen in messy file)
    "Loan Interest Income": ("Income", 420000, ["loan interest", "LOAN INTEREST INCOME", "Interest Inc."]),
    "Fee Income": ("Income", 65000, ["fees", "FEE INCOME", "Processing Fees"]),
    "Other Income": ("Income", 18000, ["other inc", "OTHER INCOME"]),
    "Staff Cost": ("Expense", 210000, ["salary", "STAFF COST", "Staff"]),
    "Rent": ("Expense", 55000, ["rent", "RENT"]),
    "IT & Software": ("Expense", 32000, ["it", "Software", "IT & SOFTWARE"]),
    "Collections Cost": ("Expense", 27000, ["collections", "COLLECTION EXP"]),
    "Admin & Office": ("Expense", 19000, ["admin", "Office Exp", "ADMIN"]),
    "Provision for NPAs": ("Expense", 48000, ["provision", "NPA PROVISION"]),
}
ALIAS = {a.lower(): c for c, (_, _, al) in CATEGORIES.items() for a in al}
BRANCHES = ["Patna", "Gaya", "Muzaffarpur", "Bhagalpur", "Darbhanga"]
MONTHS = [(2026, m) for m in range(7, 13)]  # Jul-Dec 2026


def make_messy():
    rows, n = [], 0
    for (y, m) in MONTHS:
        for cat, (typ, base, aliases) in CATEGORIES.items():
            for _ in range(random.randint(3, 6)):
                n += 1
                amt = round(base / 4 * random.uniform(0.6, 1.5), 2)
                d = date(y, m, random.randint(1, 28))
                fmt = random.choice(["%d-%m-%Y", "%d/%m/%Y", "%Y-%m-%d", "%d %b %Y"])
                amt_txt = random.choice([f"{amt:,.2f}", f"₹{amt:,.0f}", str(amt), f"Rs. {amt:,.2f}"])
                rows.append([f"TXN{n:04d}", d.strftime(fmt), random.choice(aliases + [cat]),
                             random.choice(BRANCHES), amt_txt, typ.lower() if random.random() < .5 else typ])
    # Inject the classic mess: exact duplicates, blanks, reversals, junk.
    rows += [list(r) for r in random.sample(rows, 14)]                      # duplicates
    for r in random.sample(rows, 6):
        r2 = list(r); r2[0] = r2[0] + "-R"; r2[4] = "-" + r2[4].replace("₹", "").replace("Rs. ", ""); rows.append(r2)  # reversals
    for i in range(5):
        rows.append([f"TXN9{i:03d}", "31-02-2026", "misc", "Patna", "", "Expense"])          # bad date + blank
        rows.append([f"TXN8{i:03d}", "15-11-2026", "???", "", "1,000", ""])                  # unknown category
    random.shuffle(rows)
    return rows


def parse_amount(s):
    s = re.sub(r"(₹|Rs\.?|,|\s)", "", str(s))
    return float(s) if s not in ("", "-") else None


def parse_date(s):
    for fmt in ("%d-%m-%Y", "%d/%m/%Y", "%Y-%m-%d", "%d %b %Y"):
        try:
            from datetime import datetime
            return datetime.strptime(s.strip(), fmt).date()
        except ValueError:
            pass
    return None


def clean(rows):
    seen, clean_rows, rejects = set(), [], []
    for r in rows:
        key = tuple(x.strip() for x in r)
        if key in seen:
            rejects.append(r + ["exact duplicate"]); continue
        seen.add(key)
        d, amt = parse_date(r[1]), parse_amount(r[4])
        cat = ALIAS.get(r[2].strip().lower(), r[2].strip() if r[2].strip() in CATEGORIES else None)
        if d is None: rejects.append(r + ["unparseable date"]); continue
        if amt is None: rejects.append(r + ["blank amount"]); continue
        if cat is None: rejects.append(r + ["unknown category"]); continue
        clean_rows.append([r[0], d, cat, CATEGORIES[cat][0], r[3] or "Unassigned", amt])
    clean_rows.sort(key=lambda x: (x[1], x[0]))
    return clean_rows, rejects


def ground_truth(clean_rows, rejects, messy):
    inc = sum(r[5] for r in clean_rows if r[3] == "Income")
    exp = sum(r[5] for r in clean_rows if r[3] == "Expense")
    monthly = defaultdict(lambda: [0.0, 0.0])
    for r in clean_rows:
        monthly[r[1].strftime("%Y-%m")][0 if r[3] == "Income" else 1] += r[5]
    return {"messy_rows": len(messy), "clean_rows": len(clean_rows), "reject_rows": len(rejects),
            "duplicates_removed": sum(1 for r in rejects if r[-1] == "exact duplicate"),
            "total_income": round(inc, 2), "total_expense": round(exp, 2),
            "net_surplus": round(inc - exp, 2),
            "monthly": {k: [round(v[0], 2), round(v[1], 2)] for k, v in sorted(monthly.items())}}


NAVY, TEAL, LIGHT = "12355B", "1B7F7A", "EAF2F8"
HDR = PatternFill("solid", fgColor=NAVY); HDRF = Font(bold=True, color="FFFFFF")
TITLE = Font(bold=True, size=15, color=NAVY); BOLD = Font(bold=True)
INR = '#,##0'; PCT = '0.0%'


def header(ws, row, cols, widths=None):
    for i, c in enumerate(cols, 1):
        cell = ws.cell(row=row, column=i, value=c); cell.fill = HDR; cell.font = HDRF
        cell.alignment = Alignment(horizontal="center", wrap_text=True)
    if widths:
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = ws.cell(row=row + 1, column=1).coordinate


def build_xlsx(clean_rows, rejects, gt, path):
    wb = Workbook()
    n = len(clean_rows); last = n + 1; head = last + 300  # formula headroom
    # --- Clean_Data (the only input sheet) ---
    ws = wb.active; ws.title = "Clean_Data"
    header(ws, 1, ["Txn ID", "Date", "Category", "Type", "Branch", "Amount (INR)", "Month"],
           [12, 12, 24, 10, 15, 15, 10])
    for i, r in enumerate(clean_rows, 2):
        ws.cell(row=i, column=1, value=r[0]); ws.cell(row=i, column=2, value=r[1]).number_format = "dd-mmm-yyyy"
        ws.cell(row=i, column=3, value=r[2]); ws.cell(row=i, column=4, value=r[3])
        ws.cell(row=i, column=5, value=r[4]); ws.cell(row=i, column=6, value=r[5]).number_format = INR
    for i in range(2, head + 1):
        ws.cell(row=i, column=7, value=f'=IF($B{i}="","",TEXT($B{i},"yyyy-mm"))')
    # --- Dashboard ---
    d = wb.create_sheet("Dashboard", 0)
    d.column_dimensions["A"].width = 34; d.column_dimensions["B"].width = 20
    d.column_dimensions["D"].width = 34; d.column_dimensions["E"].width = 20
    d["A1"] = "Financial Reporting Pack — Jul–Dec 2026"; d["A1"].font = TITLE
    d["A2"] = "Messy export cleaned, de-duplicated and categorised. Every figure below is a live formula over Clean_Data."
    kpis = [
        ("Total income (INR)", f'=SUMIF(Clean_Data!$D$2:$D${head},"Income",Clean_Data!$F$2:$F${head})', INR),
        ("Total expense (INR)", f'=SUMIF(Clean_Data!$D$2:$D${head},"Expense",Clean_Data!$F$2:$F${head})', INR),
        ("Net surplus (INR)", "=B4-B5", INR),
        ("Expense-to-income ratio", "=IF(B4=0,0,B5/B4)", PCT),
        ("Clean transactions", f'=COUNTA(Clean_Data!$A$2:$A${head})', '#,##0'),
        ("Rejected / duplicate rows", f'=COUNTA(Rejects_Log!$A$2:$A${len(rejects)+50})', '#,##0'),
        ("Branches reporting", len(BRANCHES), '#,##0'),
        ("Months covered", len(MONTHS), '#,##0'),
    ]
    for i, (label, val, fmt) in enumerate(kpis, 4):
        d.cell(row=i, column=1, value=label).font = BOLD
        c = d.cell(row=i, column=2, value=val); c.number_format = fmt
        d.cell(row=i, column=1).fill = PatternFill("solid", fgColor=LIGHT)
    # --- Monthly_PL ---
    mp = wb.create_sheet("Monthly_PL")
    header(mp, 1, ["Month", "Income", "Expense", "Net", "Expense ratio"], [12, 16, 16, 16, 15])
    for i, (y, m) in enumerate(MONTHS, 2):
        key = f"{y}-{m:02d}"; mp.cell(row=i, column=1, value=key)
        mp.cell(row=i, column=2, value=f'=SUMIFS(Clean_Data!$F$2:$F${head},Clean_Data!$G$2:$G${head},$A{i},Clean_Data!$D$2:$D${head},"Income")').number_format = INR
        mp.cell(row=i, column=3, value=f'=SUMIFS(Clean_Data!$F$2:$F${head},Clean_Data!$G$2:$G${head},$A{i},Clean_Data!$D$2:$D${head},"Expense")').number_format = INR
        mp.cell(row=i, column=4, value=f"=B{i}-C{i}").number_format = INR
        mp.cell(row=i, column=5, value=f"=IF(B{i}=0,0,C{i}/B{i})").number_format = PCT
    tr = len(MONTHS) + 2
    mp.cell(row=tr, column=1, value="TOTAL").font = BOLD
    for col in "BCD":
        mp.cell(row=tr, column=ord(col) - 64, value=f"=SUM({col}2:{col}{tr-1})").number_format = INR
    ch = LineChart(); ch.title = "Monthly income vs expense"; ch.height, ch.width = 7, 13
    ch.add_data(Reference(mp, min_col=2, max_col=3, min_row=1, max_row=tr - 1), titles_from_data=True)
    ch.set_categories(Reference(mp, min_col=1, min_row=2, max_row=tr - 1))
    d.add_chart(ch, "A13")
    # --- By_Category ---
    bc = wb.create_sheet("By_Category")
    header(bc, 1, ["Category", "Type", "Amount (INR)", "Share of type", "Transactions"], [26, 10, 16, 14, 14])
    for i, (cat, (typ, _, _)) in enumerate(CATEGORIES.items(), 2):
        bc.cell(row=i, column=1, value=cat); bc.cell(row=i, column=2, value=typ)
        bc.cell(row=i, column=3, value=f'=SUMIF(Clean_Data!$C$2:$C${head},$A{i},Clean_Data!$F$2:$F${head})').number_format = INR
        bc.cell(row=i, column=4, value=f'=IF(SUMIF($B$2:$B$10,$B{i},$C$2:$C$10)=0,0,$C{i}/SUMIF($B$2:$B$10,$B{i},$C$2:$C$10))').number_format = PCT
        bc.cell(row=i, column=5, value=f'=COUNTIF(Clean_Data!$C$2:$C${head},$A{i})')
    ch2 = BarChart(); ch2.title = "Amount by category"; ch2.height, ch2.width = 7, 13
    ch2.add_data(Reference(bc, min_col=3, min_row=1, max_row=10), titles_from_data=True)
    ch2.set_categories(Reference(bc, min_col=1, min_row=2, max_row=10))
    d.add_chart(ch2, "D13")
    # --- Rejects_Log ---
    rj = wb.create_sheet("Rejects_Log")
    header(rj, 1, ["Txn ID", "Date (raw)", "Category (raw)", "Branch", "Amount (raw)", "Type (raw)", "Reason"],
           [12, 13, 18, 13, 15, 11, 20])
    for i, r in enumerate(rejects, 2):
        for j, v in enumerate(r, 1):
            rj.cell(row=i, column=j, value=v)
    # --- Checks ---
    ck = wb.create_sheet("Checks")
    ck.column_dimensions["A"].width = 52; ck.column_dimensions["B"].width = 14; ck.column_dimensions["C"].width = 16
    ck["A1"] = "Integrity checks — all must read PASS"; ck["A1"].font = TITLE
    checks = [
        ("Monthly income ties to dashboard", f"=ROUND(Monthly_PL!B{tr}-Dashboard!B4,2)=0"),
        ("Monthly expense ties to dashboard", f"=ROUND(Monthly_PL!C{tr}-Dashboard!B5,2)=0"),
        ("Category income ties to dashboard", '=ROUND(SUMIF(By_Category!B2:B10,"Income",By_Category!C2:C10)-Dashboard!B4,2)=0'),
        ("Category expense ties to dashboard", '=ROUND(SUMIF(By_Category!B2:B10,"Expense",By_Category!C2:C10)-Dashboard!B5,2)=0'),
        ("Clean + rejects = messy rows received", f"=Dashboard!B8+Dashboard!B9={gt['messy_rows']}"),
        ("No blank category in Clean_Data", f'=COUNTBLANK(Clean_Data!C2:C{last})=0'),
        ("Net = income - expense", "=ROUND(Dashboard!B6-(Dashboard!B4-Dashboard!B5),2)=0"),
    ]
    for i, (label, formula) in enumerate(checks, 3):
        ck.cell(row=i, column=1, value=label)
        ck.cell(row=i, column=2, value=f'=IF({formula[1:]},"PASS","FAIL")').font = BOLD
    ck.cell(row=3 + len(checks) + 1, column=1, value="Checks passed").font = BOLD
    ck.cell(row=3 + len(checks) + 1, column=2,
            value=f'=COUNTIF(B3:B{2+len(checks)},"PASS")&" / {len(checks)}"').font = BOLD
    wb.save(path)


def main():
    messy = make_messy()
    clean_rows, rejects = clean(messy)
    gt = ground_truth(clean_rows, rejects, messy)
    os.makedirs(os.path.join(HERE, "data"), exist_ok=True)
    with open(os.path.join(HERE, "data", "messy_finance_export.csv"), "w", newline="") as f:
        w = csv.writer(f); w.writerow(["txn_id", "date", "category", "branch", "amount", "type"]); w.writerows(messy)
    with open(os.path.join(HERE, "data", "clean_transactions.csv"), "w", newline="") as f:
        w = csv.writer(f); w.writerow(["txn_id", "date", "category", "type", "branch", "amount"])
        w.writerows([[r[0], r[1].isoformat(), r[2], r[3], r[4], r[5]] for r in clean_rows])
    with open(os.path.join(HERE, "data", "ground_truth.json"), "w") as f:
        json.dump(gt, f, indent=2)
    build_xlsx(clean_rows, rejects, gt, os.path.join(HERE, "financial-reporting-pack.xlsx"))
    print(json.dumps(gt, indent=2))


if __name__ == "__main__":
    main()
