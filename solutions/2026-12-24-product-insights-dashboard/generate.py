#!/usr/bin/env python3
"""Excel Dashboard for Product Insights — fictional demo + workbook builder.

One retail sales file in; a refreshable, formula-driven product-insights
workbook out: revenue/profit by product (with ABC class), category, month
and region, discount leakage, KPI dashboard with native charts, and
integrity checks. Paste new rows into Sales (formulas pre-filled with
headroom) and every summary recalculates — nothing is hard-coded.
"""
import csv, json, os, random
from datetime import date, timedelta
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.formatting.rule import CellIsRule

HERE = os.path.dirname(os.path.abspath(__file__))
PRODUCTS = [  # name, category, list price (INR), unit cost (INR), popularity
    ("Basmati Rice 5kg", "Staples", 649, 520, 10), ("Atta 10kg", "Staples", 449, 368, 9),
    ("Mustard Oil 1L", "Staples", 185, 152, 8), ("Masala Combo Pack", "Staples", 299, 198, 5),
    ("Dishwash Gel 750ml", "Home Care", 199, 128, 7), ("Detergent 2kg", "Home Care", 340, 238, 8),
    ("Floor Cleaner 975ml", "Home Care", 220, 141, 4),
    ("Shampoo 340ml", "Personal Care", 285, 171, 6), ("Soap Pack of 4", "Personal Care", 156, 94, 7),
    ("Toothpaste 150g", "Personal Care", 110, 66, 6),
    ("Biscuits Family Pack", "Snacks", 120, 78, 9), ("Roasted Makhana 200g", "Snacks", 249, 149, 3),
]
REGIONS = ["Patna", "Lucknow", "Jaipur", "Indore"]
SEGMENTS = ["Retail", "Kirana Wholesale", "Online"]
MONTHS = [(2026, m) for m in range(7, 13)]
N_ROWS, HEADROOM = 600, 1200  # formula rows pre-filled to row HEADROOM+1

def make_rows():
    rng = random.Random(20261224)
    rows = []
    start = date(2026, 7, 1)
    for i in range(N_ROWS):
        name, cat, price, cost, pop = rng.choices(PRODUCTS, weights=[p[4] for p in PRODUCTS])[0]
        d = start + timedelta(days=rng.randrange(184))
        seasonal = 1.35 if d.month in (10, 11) else 1.0  # festive lift
        units = max(1, int(rng.gauss(6 * seasonal, 3)))
        disc = rng.choice([0, 0, 0, 0.05, 0.05, 0.10, 0.10, 0.15, 0.20])
        rows.append(dict(date=d, order=f"ORD-{10001+i}", product=name, category=cat,
                         region=rng.choice(REGIONS), segment=rng.choice(SEGMENTS),
                         units=units, price=price, cost=cost, discount=disc))
    rows.sort(key=lambda r: (r["date"], r["order"]))
    for r in rows:
        r["revenue"] = round(r["units"] * r["price"] * (1 - r["discount"]), 2)
        r["profit"] = round(r["revenue"] - r["units"] * r["cost"], 2)
        r["gross"] = r["units"] * r["price"]
    return rows

def ground_truth(rows=None):
    rows = rows or make_rows()
    rev = sum(r["revenue"] for r in rows); prof = sum(r["profit"] for r in rows)
    by_prod = {}
    for r in rows:
        p = by_prod.setdefault(r["product"], dict(revenue=0.0, profit=0.0, units=0, orders=0))
        p["revenue"] += r["revenue"]; p["profit"] += r["profit"]; p["units"] += r["units"]; p["orders"] += 1
    ranked = sorted(by_prod.items(), key=lambda kv: -kv[1]["revenue"])
    cum, abc = 0.0, {}
    for name, p in ranked:
        cum += p["revenue"] / rev
        abc[name] = "A" if cum <= 0.80 else ("B" if cum <= 0.95 else "C")
    return dict(orders=len(rows), units=sum(r["units"] for r in rows),
                revenue=round(rev, 2), profit=round(prof, 2),
                margin=prof / rev, aov=rev / len(rows),
                discount_leakage=round(sum(r["gross"] for r in rows) - rev, 2),
                top_product=ranked[0][0], top_revenue=round(ranked[0][1]["revenue"], 2),
                abc_counts={k: list(abc.values()).count(k) for k in "ABC"},
                by_product={k: {kk: round(vv, 2) if isinstance(vv, float) else vv
                                 for kk, vv in v.items()} for k, v in ranked})

NAVY, GREY = "1F3864", "D9E2F3"
hdr = Font(bold=True, color="FFFFFF"); hdr_fill = PatternFill("solid", fgColor=NAVY)
bold = Font(bold=True); title_f = Font(bold=True, size=13, color=NAVY)
MONEY, PCT, NUM = '#,##0', '0.0%', '#,##0'
LAST = HEADROOM + 1  # last formula row on Sales

def header(ws, row, labels, widths=None):
    for c, lab in enumerate(labels, 1):
        cell = ws.cell(row=row, column=c, value=lab)
        cell.font = hdr; cell.fill = hdr_fill; cell.alignment = Alignment(horizontal="center", wrap_text=True)
    if widths:
        for c, w in enumerate(widths, 1):
            from openpyxl.utils import get_column_letter
            ws.column_dimensions[get_column_letter(c)].width = w

def build():
    rows = make_rows(); gt = ground_truth(rows)
    wb = Workbook()
    # ---- Guide ----
    g = wb.active; g.title = "Guide"; g.column_dimensions["A"].width = 110
    g["A1"] = "Excel Dashboard for Product Insights (fictional sample data)"; g["A1"].font = title_f
    for i, line in enumerate([
        "Paste new sales rows into Sales columns A:J (blue). Revenue (K), profit (L) and month (M) are formulas,",
        f"pre-filled to row {LAST} — summaries use full-column ranges, so new rows flow through with no edits.",
        "Read Dashboard for KPIs, By_Product for the ABC ranking, By_Category / By_Month / By_Region for cuts,",
        "and Checks to confirm every cut reconciles to the Sales total. Discount leakage = list value minus revenue.",
        "ABC: A = products taking cumulative revenue to 80%, B to 95%, C the tail (ranked at build time; re-sort",
        "By_Product after a big data change). All sample data is fictional (INR, Jul-Dec 2026)."], 3):
        g.cell(row=i, column=1, value=line)
    # ---- Sales ----
    ws = wb.create_sheet("Sales")
    header(ws, 1, ["Date", "Order ID", "Product", "Category", "Region", "Segment",
                   "Units", "List price (INR)", "Unit cost (INR)", "Discount %",
                   "Revenue (INR)", "Profit (INR)", "Month"],
           [12, 12, 24, 15, 11, 17, 8, 15, 15, 11, 15, 14, 10])
    blue = PatternFill("solid", fgColor="DDEBF7")
    for i, r in enumerate(rows, 2):
        vals = [r["date"], r["order"], r["product"], r["category"], r["region"],
                r["segment"], r["units"], r["price"], r["cost"], r["discount"]]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(row=i, column=c, value=v); cell.fill = blue
        ws.cell(row=i, column=1).number_format = "yyyy-mm-dd"
        ws.cell(row=i, column=10).number_format = PCT
    for i in range(2, LAST + 1):
        ws.cell(row=i, column=11, value=f'=IF($B{i}="","",ROUND($G{i}*$H{i}*(1-$J{i}),2))').number_format = MONEY
        ws.cell(row=i, column=12, value=f'=IF($B{i}="","",$K{i}-$G{i}*$I{i})').number_format = MONEY
        ws.cell(row=i, column=13, value=f'=IF($B{i}="","",TEXT($A{i},"yyyy-mm"))')
    ws.freeze_panes = "A2"; ws.auto_filter.ref = f"A1:M{N_ROWS+1}"
    S = lambda col: f"Sales!${col}$2:${col}${LAST}"
    # ---- generic summary sheet ----
    def summary(title, keys, key_col, extra=None):
        sh = wb.create_sheet(title)
        labels = [title.replace("By_", ""), "Orders", "Units", "Revenue (INR)", "Profit (INR)",
                  "Margin %", "Share of revenue %"] + (extra or [])
        header(sh, 1, labels, [26, 10, 10, 16, 15, 11, 17, 14, 12])
        for i, k in enumerate(keys, 2):
            sh.cell(row=i, column=1, value=k)
            crit = f'$A{i}'
            sh.cell(row=i, column=2, value=f"=COUNTIF({S(key_col)},{crit})").number_format = NUM
            sh.cell(row=i, column=3, value=f"=SUMIF({S(key_col)},{crit},{S('G')})").number_format = NUM
            sh.cell(row=i, column=4, value=f"=SUMIF({S(key_col)},{crit},{S('K')})").number_format = MONEY
            sh.cell(row=i, column=5, value=f"=SUMIF({S(key_col)},{crit},{S('L')})").number_format = MONEY
            sh.cell(row=i, column=6, value=f"=IF($D{i}=0,0,$E{i}/$D{i})").number_format = PCT
            sh.cell(row=i, column=7, value=f"=IF(SUM({S('K')})=0,0,$D{i}/SUM({S('K')}))").number_format = PCT
        tr = len(keys) + 2
        sh.cell(row=tr, column=1, value="TOTAL").font = bold
        for c in range(2, 8):
            from openpyxl.utils import get_column_letter as gl
            cell = sh.cell(row=tr, column=c, value=f"=SUM({gl(c)}2:{gl(c)}{tr-1})")
            cell.font = bold; cell.number_format = PCT if c in (6, 7) and False else (NUM if c in (2, 3) else MONEY)
        sh.cell(row=tr, column=6, value=f"=IF($D{tr}=0,0,$E{tr}/$D{tr})").number_format = PCT
        sh.cell(row=tr, column=7, value=f"=SUM(G2:G{tr-1})").number_format = PCT
        sh.freeze_panes = "A2"
        return sh, tr
    ranked = [k for k, _ in sorted(gt["by_product"].items(), key=lambda kv: -kv[1]["revenue"])]
    bp, bp_total = summary("By_Product", ranked, "C", extra=["Cumulative %", "ABC class"])
    for i in range(2, len(ranked) + 2):
        bp.cell(row=i, column=8, value=f"=SUM($G$2:$G{i})").number_format = PCT
        bp.cell(row=i, column=9, value=f'=IF($H{i}<=0.8,"A",IF($H{i}<=0.95,"B","C"))')
    cats = sorted({p[1] for p in PRODUCTS})
    bc, bc_total = summary("By_Category", cats, "D")
    months = [f"{y}-{m:02d}" for y, m in MONTHS]
    bm, bm_total = summary("By_Month", months, "M")
    br, br_total = summary("By_Region", REGIONS, "E")
    # ---- Dashboard ----
    db = wb.create_sheet("Dashboard")
    db.column_dimensions["A"].width = 34; db.column_dimensions["B"].width = 22
    db["A1"] = "Product Insights — Dashboard (Jul-Dec 2026, fictional)"; db["A1"].font = title_f
    kpis = [
        ("Total revenue (INR)", f"=SUM({S('K')})", MONEY),
        ("Total profit (INR)", f"=SUM({S('L')})", MONEY),
        ("Profit margin %", f"=IF(B3=0,0,B4/B3)", PCT),
        ("Orders", f"=COUNTA({S('B')})", NUM),
        ("Units sold", f"=SUM({S('G')})", NUM),
        ("Average order value (INR)", f"=IF(B6=0,0,B3/B6)", MONEY),
        ("Discount leakage (INR)", f"=SUMPRODUCT({S('G')},{S('H')})-B3", MONEY),
        ("Top product", "=By_Product!A2", None),
        ("Top product revenue (INR)", "=By_Product!D2", MONEY),
        ("A-class products (80% of revenue)", '=COUNTIF(By_Product!I2:I13,"A")', NUM),
    ]
    # rows 3..12; fix self-refs: revenue row3, profit row4, orders row6
    for i, (lab, f, fmt) in enumerate(kpis, 3):
        db.cell(row=i, column=1, value=lab).font = bold
        cell = db.cell(row=i, column=2, value=f)
        if fmt: cell.number_format = fmt
    ch1 = BarChart(); ch1.title = "Revenue by product (INR)"; ch1.height, ch1.width = 8, 16
    ch1.add_data(Reference(bp, min_col=4, min_row=1, max_row=len(ranked) + 1), titles_from_data=True)
    ch1.set_categories(Reference(bp, min_col=1, min_row=2, max_row=len(ranked) + 1))
    ch1.legend = None; db.add_chart(ch1, "A14")
    ch2 = LineChart(); ch2.title = "Revenue by month (INR)"; ch2.height, ch2.width = 8, 16
    ch2.add_data(Reference(bm, min_col=4, min_row=1, max_row=len(months) + 1), titles_from_data=True)
    ch2.set_categories(Reference(bm, min_col=1, min_row=2, max_row=len(months) + 1))
    ch2.legend = None; db.add_chart(ch2, "A30")
    # ---- Checks ----
    ck = wb.create_sheet("Checks")
    header(ck, 1, ["Check", "Result", "Detail"], [52, 12, 60])
    checks = [
        ("By_Product revenue = Sales revenue", f"=By_Product!D{bp_total}-SUM({S('K')})"),
        ("By_Category revenue = Sales revenue", f"=By_Category!D{bc_total}-SUM({S('K')})"),
        ("By_Month revenue = Sales revenue", f"=By_Month!D{bm_total}-SUM({S('K')})"),
        ("By_Region revenue = Sales revenue", f"=By_Region!D{br_total}-SUM({S('K')})"),
        ("By_Product orders = Sales orders", f"=By_Product!B{bp_total}-COUNTA({S('B')})"),
        ("Revenue shares sum to 100%", f"=By_Product!G{bp_total}-1"),
        ("Dashboard revenue = Sales revenue", f"=Dashboard!B3-SUM({S('K')})"),
    ]
    for i, (lab, diff) in enumerate(checks, 2):
        ck.cell(row=i, column=1, value=lab)
        ck.cell(row=i, column=2, value=f'=IF(ABS({diff[1:]})<0.01,"PASS","FAIL")')
        ck.cell(row=i, column=3, value=diff).number_format = '0.0000'
    ck.conditional_formatting.add(f"B2:B{len(checks)+1}",
        CellIsRule(operator="equal", formula=['"FAIL"'],
                   fill=PatternFill("solid", fgColor="FFC7CE"), font=Font(color="9C0006", bold=True)))
    os.makedirs(os.path.join(HERE, "data"), exist_ok=True)
    with open(os.path.join(HERE, "data", "sales_sample.csv"), "w", newline="") as f:
        w = csv.writer(f); w.writerow(["date", "order_id", "product", "category", "region",
                                       "segment", "units", "list_price", "unit_cost", "discount_pct"])
        for r in rows:
            w.writerow([r["date"].isoformat(), r["order"], r["product"], r["category"],
                        r["region"], r["segment"], r["units"], r["price"], r["cost"], r["discount"]])
    with open(os.path.join(HERE, "data", "ground_truth.json"), "w") as f:
        json.dump(gt, f, indent=1)
    out = os.path.join(HERE, "product-insights-dashboard.xlsx")
    wb.save(out)
    print(f"built {out}: {gt['orders']} orders, revenue INR {gt['revenue']:,.0f}, "
          f"margin {gt['margin']:.1%}, top {gt['top_product']}, ABC {gt['abc_counts']}")
    return gt

if __name__ == "__main__":
    build()
