#!/usr/bin/env python3
"""Inventory MIS Pack — Excel data cleaning + stock-and-movement reporting.

Built around a representative client brief: clean operations / inventory /
staff Excel data and build inventory stock-and-movement MIS reporting.

Pipeline (all data fictional):
  data/messy_movements.csv   dirty movement export (mixed dates, SKU/warehouse
                             aliases, duplicates, blank quantities, junk rows)
  data/clean_movements.csv   cleaned, de-duplicated movement ledger
  data/ground_truth.json     independently computed totals
  inventory-mis.xlsx         Guide / Dashboard / Stock_MIS / Movements /
                             By_Warehouse / By_Category / Reorder_Queue /
                             Rejects_Log / Checks

Every Stock_MIS and Dashboard figure is a live Excel formula (SUMIFS /
COUNTIFS over Movements, SUMIF over Stock_MIS), so pasting new cleaned
movement rows into Movements (headroom to row 2500) refreshes the MIS.
Period: 1 Oct - 31 Dec 2026 (92 days). As-of date is a single named cell.
"""
import csv, json, os, random
from collections import defaultdict
from datetime import date, timedelta, datetime

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
random.seed(20261230)
AS_OF = date(2026, 12, 31)
PERIOD_DAYS = 92

WAREHOUSES = {"Patna Central": ["patna", "PATNA CENTRAL", "Patna Ctr"],
              "Gaya Depot": ["gaya", "GAYA DEPOT"],
              "Muzaffarpur Hub": ["muzaffarpur", "MUZ HUB", "Muzaffarpur Hub"]}
WH_ALIAS = {a.lower(): w for w, al in WAREHOUSES.items() for a in al + [w]}

# category: (item stems, unit-cost range INR)
CATALOGUE = {
    "Electrical": (["LED Bulb 9W", "Ceiling Fan 1200mm", "MCB 32A", "Copper Wire 1.5sqmm", "Switch Plate 6M"], (90, 2400)),
    "Plumbing": (["PVC Pipe 1in", "Brass Tap", "PTFE Tape", "Elbow Joint 1in", "Water Tank 500L"], (25, 5200)),
    "Paints": (["Emulsion Paint 4L", "Primer 1L", "Enamel 1L", "Putty 20kg", "Roller Brush"], (140, 2100)),
    "Hardware": (["Door Lock", "Hinge Pair", "Screw Box 100pc", "Padlock 50mm", "Drawer Channel"], (60, 1450)),
    "Tools": (["Cordless Drill", "Angle Grinder", "Tape Measure 5m", "Spanner Set", "Hammer 500g"], (180, 6800)),
    "Sanitary": (["Wash Basin", "WC Seat Cover", "Shower Head", "Flush Tank Kit", "Mirror 18x24"], (320, 4600)),
    "Lighting": (["Panel Light 12W", "Tube Light 20W", "Flood Light 50W", "Downlighter 7W", "Street Light 30W"], (210, 3900)),
    "Adhesives": (["Fevicol 1kg", "Silicone Sealant", "Epoxy Pack", "Masking Tape", "PVC Solvent 500ml"], (45, 620)),
}

SKUS = []  # (sku, item, category, unit_cost, reorder_level)
n = 0
for cat, (items, (lo, hi)) in CATALOGUE.items():
    for item in items:
        n += 1
        SKUS.append((f"SKU-{n:03d}", item, cat, round(random.uniform(lo, hi)), random.choice([20, 30, 40, 50, 75, 100])))
SKU_MAP = {s[0]: s for s in SKUS}


def make_messy():
    """Simulate stock chronologically so issues never drive stock negative,
    then dirty the export the way a client file usually arrives."""
    random.seed(20261231)  # deterministic regardless of import-time draws
    stock, opening, moves = {}, {}, []
    for sku, *_ in SKUS:
        for wh in WAREHOUSES:
            opening[(sku, wh)] = random.randint(0, 220)
            stock[(sku, wh)] = opening[(sku, wh)]
    dead = {random.choice(SKUS)[0] for _ in range(4)}      # no issues all quarter
    mid = 0
    for day in range(PERIOD_DAYS):
        d = date(2026, 10, 1) + timedelta(days=day)
        for _ in range(random.randint(6, 13)):
            sku, item, cat, cost, rol = random.choice(SKUS)
            wh = random.choice(list(WAREHOUSES))
            kind = random.choices(["Receipt", "Issue", "Return", "Adjustment"],
                                  weights=[30, 58, 7, 5])[0]
            if kind == "Issue" and sku in dead:
                continue
            if kind == "Issue":
                if stock[(sku, wh)] <= 0:
                    continue
                qty = random.randint(1, max(1, min(60, stock[(sku, wh)])))
                stock[(sku, wh)] -= qty
            elif kind == "Adjustment":
                qty = random.choice([-5, -3, -2, 2, 3, 5])
                if stock[(sku, wh)] + qty < 0:
                    continue
                stock[(sku, wh)] += qty
            else:
                qty = random.randint(5, 120) if kind == "Receipt" else random.randint(1, 15)
                stock[(sku, wh)] += qty
            mid += 1
            moves.append([f"MOV{mid:05d}", d, sku, wh, kind, qty])
    # Dirty it: mixed date formats, aliases, duplicates, junk.
    messy = []
    for mid_, d, sku, wh, kind, qty in moves:
        fmt = random.choice(["%d-%m-%Y", "%d/%m/%Y", "%Y-%m-%d", "%d %b %Y"])
        messy.append([mid_, d.strftime(fmt), sku.lower() if random.random() < .3 else sku,
                      random.choice(WAREHOUSES[wh] + [wh]),
                      kind.lower() if random.random() < .4 else kind, str(qty)])
    messy += [list(r) for r in random.sample(messy, 18)]                      # exact duplicates
    for i in range(6):
        messy.append([f"MOV9{i:04d}", "31-02-2026", "SKU-001", "Patna Central", "Issue", ""])   # bad date + blank
        messy.append([f"MOV8{i:04d}", "15-11-2026", "SKU-999", "Nowhere", "Issue", "10"])       # unknown sku/wh
        messy.append([f"MOV7{i:04d}", "20-11-2026", "SKU-002", "Gaya Depot", "Transfer?", "5"]) # unknown type
    random.shuffle(messy)
    return opening, messy


def parse_date(s):
    for fmt in ("%d-%m-%Y", "%d/%m/%Y", "%Y-%m-%d", "%d %b %Y"):
        try:
            return datetime.strptime(s.strip(), fmt).date()
        except ValueError:
            pass
    return None


def clean(messy):
    seen, rows, rejects = set(), [], []
    for r in messy:
        key = tuple(x.strip() for x in r)
        if key in seen:
            rejects.append(r + ["exact duplicate"]); continue
        seen.add(key)
        d = parse_date(r[1])
        sku = r[2].strip().upper()
        wh = WH_ALIAS.get(r[3].strip().lower())
        kind = r[4].strip().title()
        try:
            qty = int(r[5])
        except ValueError:
            qty = None
        if d is None: rejects.append(r + ["unparseable date"]); continue
        if sku not in SKU_MAP: rejects.append(r + ["unknown SKU"]); continue
        if wh is None: rejects.append(r + ["unknown warehouse"]); continue
        if kind not in ("Receipt", "Issue", "Return", "Adjustment"):
            rejects.append(r + ["unknown movement type"]); continue
        if qty is None: rejects.append(r + ["blank quantity"]); continue
        rows.append([r[0], d, sku, wh, kind, qty])
    rows.sort(key=lambda x: (x[1], x[0]))
    return rows, rejects


def stock_rows(opening, moves):
    """Per SKU x warehouse ground truth."""
    agg = defaultdict(lambda: {"Receipt": 0, "Issue": 0, "Return": 0, "Adjustment": 0})
    for _, _, sku, wh, kind, qty in moves:
        agg[(sku, wh)][kind] += qty
    out = []
    for sku, item, cat, cost, rol in SKUS:
        for wh in WAREHOUSES:
            a = agg[(sku, wh)]
            op = opening[(sku, wh)]
            closing = op + a["Receipt"] + a["Return"] + a["Adjustment"] - a["Issue"]
            out.append(dict(sku=sku, item=item, cat=cat, wh=wh, cost=cost, rol=rol,
                            opening=op, **{k.lower(): v for k, v in a.items()},
                            closing=closing, value=closing * cost))
    return out


def status(r):
    if r["closing"] <= 0: return "Out of stock"
    if r["closing"] <= r["rol"]: return "Below reorder"
    if r["issue"] == 0: return "Dead stock"
    if r["closing"] > 4 * r["rol"]: return "Overstocked"
    return "Healthy"


NAVY, TEAL, LIGHT = "12355B", "1B7F7A", "EAF2F8"
HDR = PatternFill("solid", fgColor=NAVY); HDRF = Font(bold=True, color="FFFFFF")
TITLE = Font(bold=True, size=15, color=NAVY); BOLD = Font(bold=True)
INR = '#,##0'; NUM = '#,##0'


def header(ws, row, cols, widths=None):
    for i, c in enumerate(cols, 1):
        cell = ws.cell(row=row, column=i, value=c); cell.fill = HDR; cell.font = HDRF
        cell.alignment = Alignment(horizontal="center", wrap_text=True, vertical="center")
    ws.row_dimensions[row].height = 30
    if widths:
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = ws.cell(row=row + 1, column=1).coordinate


def build(opening, moves, rejects, messy_count):
    rows = stock_rows(opening, moves)
    for r in rows:
        r["status"] = status(r)
    gt = {
        "messy_rows": messy_count, "clean_rows": len(moves), "reject_rows": len(rejects),
        "duplicates_removed": sum(1 for r in rejects if r[-1] == "exact duplicate"),
        "stock_lines": len(rows),
        "closing_units": sum(r["closing"] for r in rows),
        "stock_value_inr": sum(r["value"] for r in rows),
        "below_reorder_lines": sum(1 for r in rows if r["status"] in ("Below reorder", "Out of stock")),
        "dead_stock_lines": sum(1 for r in rows if r["status"] == "Dead stock"),
        "dead_stock_value_inr": sum(r["value"] for r in rows if r["status"] == "Dead stock"),
        "issues_units": sum(r["issue"] for r in rows),
        "receipts_units": sum(r["receipt"] for r in rows),
        "by_warehouse_value": {wh: sum(r["value"] for r in rows if r["wh"] == wh) for wh in WAREHOUSES},
        "by_category_value": {c: sum(r["value"] for r in rows if r["cat"] == c) for c in CATALOGUE},
    }
    wb = Workbook()

    # Guide
    ws = wb.active; ws.title = "Guide"
    ws.column_dimensions["A"].width = 110
    lines = [
        ("Inventory MIS Pack", TITLE),
        ("Stock-and-movement MIS for a fictional building-materials distributor, 1 Oct - 31 Dec 2026.", None),
        ("", None),
        ("HOW TO USE", BOLD),
        ("1. Paste new cleaned movement rows into Movements (columns A-F). Formulas read to row 2500.", None),
        ("2. Stock_MIS, By_Warehouse, By_Category, Reorder_Queue and Dashboard refresh automatically.", None),
        ("3. Opening stock, unit cost and reorder level live on Stock_MIS (columns E, F, G) - edit there.", None),
        ("4. Change the as-of date on Dashboard cell B2 only; days-cover uses the 92-day quarter.", None),
        ("5. Rejects_Log shows every dirty row removed in cleaning, with the reason - nothing is silently dropped.", None),
        ("", None),
        ("DEFINITIONS", BOLD),
        ("Closing = Opening + Receipts + Returns + Adjustments - Issues (live SUMIFS over Movements).", None),
        ("Status: Out of stock (closing 0) / Below reorder (closing <= reorder level) / Dead stock (no issues all quarter)", None),
        ("        / Overstocked (closing > 4x reorder level) / Healthy.", None),
        ("Days cover = Closing / (Issues / 92). Suggested order = 2 x reorder level - closing, floored at 0.", None),
        ("All names, SKUs and quantities are fictional demo data.", None),
    ]
    for i, (txt, font) in enumerate(lines, 1):
        c = ws.cell(row=i, column=1, value=txt)
        if font: c.font = font

    # Movements (created before Stock_MIS formulas reference it; order fixed later)
    mv = wb.create_sheet("Movements")
    header(mv, 1, ["Movement ID", "Date", "SKU", "Warehouse", "Type", "Quantity"],
           [14, 13, 11, 19, 13, 11])
    for i, (mid_, d, sku, wh, kind, qty) in enumerate(moves, 2):
        mv.cell(row=i, column=1, value=mid_)
        c = mv.cell(row=i, column=2, value=d); c.number_format = "yyyy-mm-dd"
        mv.cell(row=i, column=3, value=sku); mv.cell(row=i, column=4, value=wh)
        mv.cell(row=i, column=5, value=kind); mv.cell(row=i, column=6, value=qty)

    # Stock_MIS
    sm = wb.create_sheet("Stock_MIS")
    cols = ["SKU", "Item", "Category", "Warehouse", "Unit Cost (INR)", "Reorder Level",
            "Opening", "Receipts", "Returns", "Adjustments", "Issues", "Closing",
            "Stock Value (INR)", "Status", "Days Cover", "Suggested Order"]
    header(sm, 1, cols, [11, 24, 13, 19, 14, 13, 10, 10, 10, 12, 10, 10, 16, 15, 11, 15])
    # NOTE: columns E/F are cost/rol; G opening. Formulas below match this layout.
    last = 1 + len(rows)
    for i, r in enumerate(rows, 2):
        sm.cell(row=i, column=1, value=r["sku"]); sm.cell(row=i, column=2, value=r["item"])
        sm.cell(row=i, column=3, value=r["cat"]); sm.cell(row=i, column=4, value=r["wh"])
        sm.cell(row=i, column=5, value=r["cost"]).number_format = INR
        sm.cell(row=i, column=6, value=r["rol"])
        sm.cell(row=i, column=7, value=r["opening"])
        for col, kind in ((8, "Receipt"), (9, "Return"), (10, "Adjustment"), (11, "Issue")):
            sm.cell(row=i, column=col, value=(
                f'=SUMIFS(Movements!$F$2:$F$2500,Movements!$C$2:$C$2500,$A{i},'
                f'Movements!$D$2:$D$2500,$D{i},Movements!$E$2:$E$2500,"{kind}")'))
        sm.cell(row=i, column=12, value=f"=G{i}+H{i}+I{i}+J{i}-K{i}").number_format = NUM
        sm.cell(row=i, column=13, value=f"=L{i}*E{i}").number_format = INR
        sm.cell(row=i, column=14, value=(
            f'=IF(L{i}<=0,"Out of stock",IF(L{i}<=F{i},"Below reorder",'
            f'IF(K{i}=0,"Dead stock",IF(L{i}>4*F{i},"Overstocked","Healthy"))))'))
        sm.cell(row=i, column=15, value=f'=IF(K{i}=0,"-",ROUND(L{i}/(K{i}/{PERIOD_DAYS}),0))')
        sm.cell(row=i, column=16, value=f"=MAX(0,2*F{i}-L{i})")

    # By_Warehouse / By_Category
    def summary(sheet, title, keys, key_col):
        s = wb.create_sheet(sheet)
        header(s, 1, [title, "Stock Lines", "Closing Units", "Stock Value (INR)",
                      "Below Reorder", "Dead Stock Lines"], [24, 13, 15, 18, 15, 16])
        for i, k in enumerate(keys, 2):
            s.cell(row=i, column=1, value=k)
            s.cell(row=i, column=2, value=f'=COUNTIF(Stock_MIS!${key_col}$2:${key_col}${last},$A{i})')
            s.cell(row=i, column=3, value=f'=SUMIF(Stock_MIS!${key_col}$2:${key_col}${last},$A{i},Stock_MIS!$L$2:$L${last})').number_format = NUM
            s.cell(row=i, column=4, value=f'=SUMIF(Stock_MIS!${key_col}$2:${key_col}${last},$A{i},Stock_MIS!$M$2:$M${last})').number_format = INR
            s.cell(row=i, column=5, value=(f'=COUNTIFS(Stock_MIS!${key_col}$2:${key_col}${last},$A{i},'
                                            f'Stock_MIS!$N$2:$N${last},"Below reorder")+'
                                            f'COUNTIFS(Stock_MIS!${key_col}$2:${key_col}${last},$A{i},'
                                            f'Stock_MIS!$N$2:$N${last},"Out of stock")'))
            s.cell(row=i, column=6, value=(f'=COUNTIFS(Stock_MIS!${key_col}$2:${key_col}${last},$A{i},'
                                            f'Stock_MIS!$N$2:$N${last},"Dead stock")'))
        return s
    bw = summary("By_Warehouse", "Warehouse", list(WAREHOUSES), "D")
    bc = summary("By_Category", "Category", list(CATALOGUE), "C")

    # Reorder_Queue: python-sorted urgency list, quantities formula-linked to Stock_MIS
    rq = wb.create_sheet("Reorder_Queue")
    header(rq, 1, ["Priority", "SKU", "Item", "Warehouse", "Closing", "Reorder Level",
                   "Suggested Order", "Order Value (INR)"],
           [10, 11, 24, 19, 10, 14, 16, 17])
    queue = [(i + 2, r) for i, r in enumerate(rows)
             if r["status"] in ("Out of stock", "Below reorder")]
    queue.sort(key=lambda t: (t[1]["closing"] - t[1]["rol"]))
    for j, (src, r) in enumerate(queue, 2):
        rq.cell(row=j, column=1, value=j - 1)
        rq.cell(row=j, column=2, value=r["sku"]); rq.cell(row=j, column=3, value=r["item"])
        rq.cell(row=j, column=4, value=r["wh"])
        rq.cell(row=j, column=5, value=f"=Stock_MIS!L{src}")
        rq.cell(row=j, column=6, value=f"=Stock_MIS!F{src}")
        rq.cell(row=j, column=7, value=f"=Stock_MIS!P{src}")
        rq.cell(row=j, column=8, value=f"=G{j}*Stock_MIS!E{src}").number_format = INR
    gt["reorder_queue_lines"] = len(queue)

    # Rejects_Log
    rj = wb.create_sheet("Rejects_Log")
    header(rj, 1, ["Movement ID", "Date (raw)", "SKU (raw)", "Warehouse (raw)",
                   "Type (raw)", "Quantity (raw)", "Reason"],
           [14, 14, 12, 19, 14, 14, 22])
    for i, r in enumerate(rejects, 2):
        for j, v in enumerate(r, 1):
            rj.cell(row=i, column=j, value=v)

    # Dashboard
    db = wb.create_sheet("Dashboard", 1)
    db.column_dimensions["A"].width = 34; db.column_dimensions["B"].width = 22
    db.column_dimensions["C"].width = 34; db.column_dimensions["D"].width = 22
    db["A1"] = "Inventory MIS — Dashboard"; db["A1"].font = TITLE
    db["A2"] = "As of"; db["A2"].font = BOLD
    db["B2"] = AS_OF; db["B2"].number_format = "yyyy-mm-dd"
    kpis = [
        ("Stock lines (SKU x warehouse)", f"=COUNTA(Stock_MIS!A2:A{last})", NUM),
        ("Closing units", f"=SUM(Stock_MIS!L2:L{last})", NUM),
        ("Stock value (INR)", f"=SUM(Stock_MIS!M2:M{last})", INR),
        ("Issues in quarter (units)", f"=SUM(Stock_MIS!K2:K{last})", NUM),
        ("Receipts in quarter (units)", f"=SUM(Stock_MIS!H2:H{last})", NUM),
        ("Lines below reorder / out", f'=COUNTIF(Stock_MIS!N2:N{last},"Below reorder")+COUNTIF(Stock_MIS!N2:N{last},"Out of stock")', NUM),
        ("Dead-stock lines", f'=COUNTIF(Stock_MIS!N2:N{last},"Dead stock")', NUM),
        ("Dead-stock value (INR)", f'=SUMIF(Stock_MIS!N2:N{last},"Dead stock",Stock_MIS!M2:M{last})', INR),
        ("Overstocked lines", f'=COUNTIF(Stock_MIS!N2:N{last},"Overstocked")', NUM),
        ("Clean movements", f"=COUNTA(Movements!A2:A2500)", NUM),
        ("Rejected dirty rows", f"=COUNTA(Rejects_Log!A2:A2500)", NUM),
    ]
    for i, (label, formula, fmt) in enumerate(kpis, 4):
        db.cell(row=i, column=1, value=label).font = BOLD
        c = db.cell(row=i, column=2, value=formula); c.number_format = fmt
        c.fill = PatternFill("solid", fgColor=LIGHT)
    ch1 = BarChart(); ch1.title = "Stock value by warehouse (INR)"; ch1.style = 10
    ch1.add_data(Reference(bw, min_col=4, min_row=1, max_row=1 + len(WAREHOUSES)), titles_from_data=True)
    ch1.set_categories(Reference(bw, min_col=1, min_row=2, max_row=1 + len(WAREHOUSES)))
    ch1.height, ch1.width = 7, 13
    db.add_chart(ch1, "A16")
    ch2 = BarChart(); ch2.title = "Stock value by category (INR)"; ch2.style = 10
    ch2.add_data(Reference(bc, min_col=4, min_row=1, max_row=1 + len(CATALOGUE)), titles_from_data=True)
    ch2.set_categories(Reference(bc, min_col=1, min_row=2, max_row=1 + len(CATALOGUE)))
    ch2.height, ch2.width = 7, 15
    db.add_chart(ch2, "A31")

    # Checks — each must read PASS after recalculation
    ck = wb.create_sheet("Checks")
    header(ck, 1, ["#", "Check", "Result"], [6, 78, 12])
    checks = [
        ("Closing identity: sum(closing) = opening+receipts+returns+adjustments-issues",
         f'=IF(SUM(Stock_MIS!L2:L{last})=SUM(Stock_MIS!G2:G{last})+SUM(Stock_MIS!H2:H{last})'
         f'+SUM(Stock_MIS!I2:I{last})+SUM(Stock_MIS!J2:J{last})-SUM(Stock_MIS!K2:K{last}),"PASS","FAIL")'),
        ("Movement ledger ties: Stock_MIS issues = SUMIF(Movements, Issue)",
         f'=IF(SUM(Stock_MIS!K2:K{last})=SUMIF(Movements!E2:E2500,"Issue",Movements!F2:F2500),"PASS","FAIL")'),
        ("Dashboard stock value = Stock_MIS stock value",
         f'=IF(Dashboard!B6=SUM(Stock_MIS!M2:M{last}),"PASS","FAIL")'),
        ("Warehouse split ties to total stock value",
         f'=IF(SUM(By_Warehouse!D2:D{1+len(WAREHOUSES)})=SUM(Stock_MIS!M2:M{last}),"PASS","FAIL")'),
        ("Category split ties to total stock value",
         f'=IF(SUM(By_Category!D2:D{1+len(CATALOGUE)})=SUM(Stock_MIS!M2:M{last}),"PASS","FAIL")'),
        ("No negative closing stock",
         f'=IF(MIN(Stock_MIS!L2:L{last})>=0,"PASS","FAIL")'),
        ("Reorder queue count = below-reorder + out-of-stock lines",
         f'=IF(COUNTA(Reorder_Queue!A2:A2500)=COUNTIF(Stock_MIS!N2:N{last},"Below reorder")'
         f'+COUNTIF(Stock_MIS!N2:N{last},"Out of stock"),"PASS","FAIL")'),
    ]
    for i, (label, formula) in enumerate(checks, 2):
        ck.cell(row=i, column=1, value=i - 1)
        ck.cell(row=i, column=2, value=label)
        ck.cell(row=i, column=3, value=formula).font = BOLD

    order = ["Guide", "Dashboard", "Stock_MIS", "Movements", "By_Warehouse",
             "By_Category", "Reorder_Queue", "Rejects_Log", "Checks"]
    wb._sheets = [wb[s] for s in order]
    return wb, gt


def main():
    opening, messy = make_messy()
    moves, rejects = clean(messy)
    os.makedirs(os.path.join(HERE, "data"), exist_ok=True)
    with open(os.path.join(HERE, "data", "messy_movements.csv"), "w", newline="") as f:
        w = csv.writer(f); w.writerow(["movement_id", "date", "sku", "warehouse", "type", "quantity"]); w.writerows(messy)
    with open(os.path.join(HERE, "data", "clean_movements.csv"), "w", newline="") as f:
        w = csv.writer(f); w.writerow(["movement_id", "date", "sku", "warehouse", "type", "quantity"])
        w.writerows([[m[0], m[1].isoformat(), m[2], m[3], m[4], m[5]] for m in moves])
    wb, gt = build(opening, moves, rejects, len(messy))
    with open(os.path.join(HERE, "data", "ground_truth.json"), "w") as f:
        json.dump(gt, f, indent=2)
    wb.save(os.path.join(HERE, "inventory-mis.xlsx"))
    print(json.dumps(gt, indent=2))


if __name__ == "__main__":
    main()
