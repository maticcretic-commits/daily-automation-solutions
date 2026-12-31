#!/usr/bin/env python3
"""Automated Manufacturing Excel Dashboard - reference implementation.

Fictional plant data. Builds a messy shift-production export, cleans it with
an audit trail, then builds a live-formula Excel dashboard (production,
scrap, labour, downtime) whose figures tie to Python ground truth.
"""
import csv, json, os, random
from collections import Counter, defaultdict
from datetime import date, timedelta

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
random.seed(20261231)

LINES = ["Line 1", "Line 2", "Line 3"]
LINE_ALIASES = {"Line 1": ["Line 1", "LINE-1", " line 1 "],
                "Line 2": ["Line 2", "L2", "line-2"],
                "Line 3": ["Line 3", "LINE 3", "L-3"]}
PRODUCTS = ["Gear Housing", "Shaft", "Bracket", "Valve Body"]
SHIFTS = ["A", "B", "C"]
REASONS = ["Tool wear", "Setup error", "Material defect", "Handling damage", "Machine fault"]
# Line 3 runs dirtier on purpose so the dashboard has a story to tell.
SCRAP_RATE = {"Line 1": 0.018, "Line 2": 0.027, "Line 3": 0.052}
ATTAIN = {"Line 1": 0.97, "Line 2": 0.93, "Line 3": 0.86}

FIELDS = ["date", "line", "product", "shift", "planned_units", "produced_units",
          "good_units", "scrap_units", "labour_hours", "downtime_min", "scrap_reason"]


def make_clean_rows():
    rows, d = [], date(2026, 10, 1)
    while d <= date(2026, 12, 31):
        if d.weekday() != 6:  # plant closed Sundays
            for line in LINES:
                for shift in SHIFTS:
                    planned = random.choice([800, 900, 1000, 1100])
                    produced = max(0, int(planned * random.gauss(ATTAIN[line], 0.05)))
                    scrap = int(produced * max(0.0, random.gauss(SCRAP_RATE[line], 0.008)))
                    rows.append({
                        "date": d.isoformat(), "line": line,
                        "product": random.choice(PRODUCTS), "shift": shift,
                        "planned_units": planned, "produced_units": produced,
                        "good_units": produced - scrap, "scrap_units": scrap,
                        "labour_hours": round(random.uniform(38, 52), 1),
                        "downtime_min": random.choice([0, 0, 15, 30, 45, 60, 90]),
                        "scrap_reason": random.choices(
                            REASONS, weights=[35, 15, 25, 10, 15])[0] if scrap else "None",
                    })
        d += timedelta(days=1)
    return rows


def make_messy(clean):
    messy = []
    for r in clean:
        m = dict(r)
        m["line"] = random.choice(LINE_ALIASES[r["line"]])
        y, mo, dd = r["date"].split("-")
        m["date"] = random.choice([r["date"], f"{dd}/{mo}/{y}", f"{dd}-{mo}-{y}"])
        messy.append(m)
    # Inject defects: exact duplicates, blanks, impossible rows, unknown line.
    messy += [dict(random.choice(messy)) for _ in range(18)]
    for _ in range(6):
        m = dict(random.choice(messy)); m["produced_units"] = ""; messy.append(m)
    for _ in range(5):
        m = dict(random.choice(messy))
        m["scrap_units"] = int(m["produced_units"] or 0) + 50; messy.append(m)
    for _ in range(4):
        m = dict(random.choice(messy)); m["line"] = "Line 9"; messy.append(m)
    for _ in range(3):
        m = dict(random.choice(messy)); m["labour_hours"] = -4; messy.append(m)
    random.shuffle(messy)
    return messy


ALIAS_MAP = {a.strip().upper().replace("-", " "): k
             for k, v in LINE_ALIASES.items() for a in v}
ALIAS_MAP.update({"L2": "Line 2", "L 3": "Line 3"})


def parse_date(s):
    s = str(s).strip()
    if "-" in s and len(s.split("-")[0]) == 4:
        y, mo, dd = s.split("-")
    elif "/" in s:
        dd, mo, y = s.split("/")
    else:
        dd, mo, y = s.split("-")
    return date(int(y), int(mo), int(dd)).isoformat()


def clean_rows(messy):
    clean, rejects, seen = [], [], set()
    for i, m in enumerate(messy, start=2):
        key = tuple(str(m[f]) for f in FIELDS)
        def reject(reason):
            rejects.append({"source_row": i, "reason": reason,
                            **{f: m[f] for f in FIELDS}})
        if key in seen:
            reject("exact duplicate"); continue
        seen.add(key)
        line = ALIAS_MAP.get(str(m["line"]).strip().upper().replace("-", " "))
        if line is None:
            reject("unknown line"); continue
        try:
            planned, produced = int(m["planned_units"]), int(m["produced_units"])
            good, scrap = int(m["good_units"]), int(m["scrap_units"])
            labour, downtime = float(m["labour_hours"]), int(m["downtime_min"])
        except (ValueError, TypeError):
            reject("missing/non-numeric quantity"); continue
        if min(planned, produced, good, scrap, downtime) < 0 or labour <= 0:
            reject("negative quantity or labour"); continue
        if scrap > produced or good + scrap != produced:
            reject("good + scrap != produced"); continue
        try:
            iso = parse_date(m["date"])
        except Exception:
            reject("unparseable date"); continue
        clean.append({"date": iso, "line": line, "product": m["product"],
                      "shift": m["shift"], "planned_units": planned,
                      "produced_units": produced, "good_units": good,
                      "scrap_units": scrap, "labour_hours": labour,
                      "downtime_min": downtime, "scrap_reason": m["scrap_reason"]})
    clean.sort(key=lambda r: (r["date"], r["line"], r["shift"]))
    return clean, rejects


def ground_truth(clean, rejects, messy_n):
    tot = lambda f: sum(r[f] for r in clean)
    by_line = {}
    for line in LINES:
        rs = [r for r in clean if r["line"] == line]
        p, s = sum(r["produced_units"] for r in rs), sum(r["scrap_units"] for r in rs)
        by_line[line] = {"produced": p, "scrap": s,
                         "scrap_pct": round(100 * s / p, 2) if p else 0}
    pareto = Counter()
    for r in clean:
        if r["scrap_reason"] != "None":
            pareto[r["scrap_reason"]] += r["scrap_units"]
    return {
        "messy_rows": messy_n, "clean_rows": len(clean), "reject_rows": len(rejects),
        "duplicate_rejects": sum(1 for r in rejects if r["reason"] == "exact duplicate"),
        "planned": tot("planned_units"), "produced": tot("produced_units"),
        "good": tot("good_units"), "scrap": tot("scrap_units"),
        "scrap_pct": round(100 * tot("scrap_units") / tot("produced_units"), 2),
        "attainment_pct": round(100 * tot("produced_units") / tot("planned_units"), 2),
        "labour_hours": round(tot("labour_hours"), 1),
        "good_per_labour_hour": round(tot("good_units") / tot("labour_hours"), 2),
        "downtime_hours": round(tot("downtime_min") / 60, 1),
        "by_line": by_line,
        "scrap_pareto": dict(pareto.most_common()),
    }


# ---------------- workbook ----------------
HDR = PatternFill("solid", fgColor="1F4E79")
HDR_FONT = Font(color="FFFFFF", bold=True)
TITLE = Font(size=16, bold=True, color="1F4E79")
KPI_FONT = Font(size=14, bold=True)
HEADROOM = 2000  # Production rows 2..2000


def header(ws, row, values, widths=None):
    for c, v in enumerate(values, 1):
        cell = ws.cell(row=row, column=c, value=v)
        cell.fill, cell.font = HDR, HDR_FONT
        cell.alignment = Alignment(horizontal="center", wrap_text=True)
    if widths:
        for c, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(c)].width = w
    ws.freeze_panes = ws.cell(row=row + 1, column=1).coordinate


def build_workbook(clean, rejects, gt, path):
    wb = Workbook()
    P = f"Production!$A$2:$K${HEADROOM}"  # noqa: F841 (documented range)
    col = {f: get_column_letter(i + 1) for i, f in enumerate(FIELDS)}
    rng = lambda f: f"Production!${col[f]}$2:${col[f]}${HEADROOM}"

    ws = wb.active; ws.title = "Guide"
    ws.column_dimensions["A"].width = 110
    guide = [
        "Automated Manufacturing Excel Dashboard — how to use",
        "",
        "1. Paste cleaned shift rows into Production (columns A:K). Every KPI,",
        "   split and check is a live formula — nothing is a pasted value.",
        "2. Dashboard: plant KPIs + charts. By_Line / By_Product / By_Month:",
        "   SUMIFS splits that tie back to the totals. Scrap_Pareto ranks",
        "   scrap reasons. Rejects_Log lists every dirty row dropped, with why.",
        "3. Checks must all read PASS before the numbers are shared.",
        "",
        "Definitions: scrap % = scrap / produced. Yield = good / produced.",
        "Plan attainment = produced / planned. Productivity = good units per",
        "labour hour. All demo data is fictional.",
    ]
    for i, line in enumerate(guide, 1):
        c = ws.cell(row=i, column=1, value=line)
        if i == 1:
            c.font = TITLE

    # Production ledger first (formulas reference it)
    prod = wb.create_sheet("Production")
    header(prod, 1, FIELDS + ["month", "yield_pct", "scrap_pct", "good_per_labour_hr"],
           widths=[12, 10, 15, 7, 13, 14, 11, 11, 13, 13, 16, 10, 10, 10, 16])
    for r, row in enumerate(clean, 2):
        for c, f in enumerate(FIELDS, 1):
            v = row[f]
            if f == "date":
                y, mo, dd = map(int, v.split("-")); v = date(y, mo, dd)
            cell = prod.cell(row=r, column=c, value=v)
            if f == "date":
                cell.number_format = "yyyy-mm-dd"
        prod.cell(row=r, column=12, value=f'=TEXT(A{r},"yyyy-mm")')
        prod.cell(row=r, column=13, value=f'=IF(F{r}=0,"",G{r}/F{r})').number_format = "0.0%"
        prod.cell(row=r, column=14, value=f'=IF(F{r}=0,"",H{r}/F{r})').number_format = "0.0%"
        prod.cell(row=r, column=15, value=f'=IF(I{r}=0,"",G{r}/I{r})').number_format = "0.00"

    dash = wb.create_sheet("Dashboard", 1)
    dash.column_dimensions["A"].width = 34
    dash.column_dimensions["B"].width = 20
    dash.column_dimensions["D"].width = 34
    dash.column_dimensions["E"].width = 20
    dash["A1"] = "Manufacturing Dashboard — Q4 2026 (fictional demo)"
    dash["A1"].font = TITLE
    kpis = [
        ("Planned units", f"=SUM({rng('planned_units')})", "#,##0"),
        ("Produced units", f"=SUM({rng('produced_units')})", "#,##0"),
        ("Good units", f"=SUM({rng('good_units')})", "#,##0"),
        ("Scrap units", f"=SUM({rng('scrap_units')})", "#,##0"),
        ("Scrap %", "=IF(B3=0,0,B5/B3)", "0.00%"),
        ("Yield %", "=IF(B3=0,0,B4/B3)", "0.00%"),
        ("Plan attainment %", "=IF(B2=0,0,B3/B2)", "0.00%"),
        ("Labour hours", f"=SUM({rng('labour_hours')})", "#,##0.0"),
        ("Good units / labour hour", "=IF(B9=0,0,B4/B9)", "0.00"),
        ("Downtime (hours)", f"=SUM({rng('downtime_min')})/60", "#,##0.0"),
        ("Shift records", f"=COUNTA({rng('date')})", "#,##0"),
    ]
    for i, (label, formula, fmt) in enumerate(kpis, 2):
        dash.cell(row=i, column=1, value=label)
        c = dash.cell(row=i, column=2, value=formula)
        c.number_format, c.font = fmt, KPI_FONT

    def split_sheet(name, key_field, keys):
        s = wb.create_sheet(name)
        header(s, 1, [key_field, "planned", "produced", "good", "scrap",
                      "scrap_pct", "attainment_pct", "labour_hours",
                      "good_per_labour_hr", "downtime_min"],
               widths=[18, 13, 13, 13, 11, 11, 14, 13, 17, 13])
        crit = rng(key_field) if key_field != "month" else f"Production!$L$2:$L${HEADROOM}"
        for r, k in enumerate(keys, 2):
            s.cell(row=r, column=1, value=k)
            for c, f in enumerate(["planned_units", "produced_units", "good_units",
                                   "scrap_units"], 2):
                s.cell(row=r, column=c,
                       value=f"=SUMIFS({rng(f)},{crit},$A{r})").number_format = "#,##0"
            s.cell(row=r, column=6, value=f"=IF(C{r}=0,0,E{r}/C{r})").number_format = "0.00%"
            s.cell(row=r, column=7, value=f"=IF(B{r}=0,0,C{r}/B{r})").number_format = "0.00%"
            s.cell(row=r, column=8,
                   value=f"=SUMIFS({rng('labour_hours')},{crit},$A{r})").number_format = "#,##0.0"
            s.cell(row=r, column=9, value=f"=IF(H{r}=0,0,D{r}/H{r})").number_format = "0.00"
            s.cell(row=r, column=10,
                   value=f"=SUMIFS({rng('downtime_min')},{crit},$A{r})").number_format = "#,##0"
        return s

    by_line = split_sheet("By_Line", "line", LINES)
    split_sheet("By_Product", "product", PRODUCTS)
    split_sheet("By_Month", "month", ["2026-10", "2026-11", "2026-12"])

    pareto = wb.create_sheet("Scrap_Pareto")
    header(pareto, 1, ["scrap_reason", "scrap_units", "share_pct", "cumulative_pct"],
           widths=[20, 14, 12, 16])
    ordered = [r for r, _ in Counter(gt["scrap_pareto"]).most_common()]
    for r, reason in enumerate(ordered, 2):
        pareto.cell(row=r, column=1, value=reason)
        pareto.cell(row=r, column=2,
                    value=f"=SUMIFS({rng('scrap_units')},{rng('scrap_reason')},$A{r})"
                    ).number_format = "#,##0"
        pareto.cell(row=r, column=3,
                    value=f"=IF(SUM($B$2:$B$6)=0,0,B{r}/SUM($B$2:$B$6))").number_format = "0.0%"
        pareto.cell(row=r, column=4,
               value=f"=SUM($C$2:C{r})").number_format = "0.0%"

    rej = wb.create_sheet("Rejects_Log")
    header(rej, 1, ["source_row", "reason"] + FIELDS,
           widths=[12, 28] + [13] * len(FIELDS))
    for r, row in enumerate(rejects, 2):
        rej.cell(row=r, column=1, value=row["source_row"])
        rej.cell(row=r, column=2, value=row["reason"])
        for c, f in enumerate(FIELDS, 3):
            rej.cell(row=r, column=c, value=row[f])

    checks = wb.create_sheet("Checks")
    header(checks, 1, ["check", "expected", "actual", "result"], widths=[46, 16, 16, 12])
    rows = [
        ("Produced = good + scrap (dashboard)", "=Dashboard!B3",
         "=Dashboard!B4+Dashboard!B5"),
        ("By_Line produced ties to dashboard", "=Dashboard!B3",
         "=SUM(By_Line!C2:C4)"),
        ("By_Product scrap ties to dashboard", "=Dashboard!B5",
         "=SUM(By_Product!E2:E5)"),
        ("By_Month produced ties to dashboard", "=Dashboard!B3",
         "=SUM(By_Month!C2:C4)"),
        ("Scrap pareto ties to dashboard scrap", "=Dashboard!B5",
         "=SUM(Scrap_Pareto!B2:B6)"),
        ("Clean + rejects = messy rows", str(gt["messy_rows"]),
         f"=Dashboard!B12+COUNTA(Rejects_Log!A2:A{HEADROOM})"),
        ("No negative scrap in ledger", "0",
         f"=COUNTIF({rng('scrap_units')},\"<0\")"),
    ]
    for r, (label, exp, act) in enumerate(rows, 2):
        checks.cell(row=r, column=1, value=label)
        checks.cell(row=r, column=2, value=f"={exp}" if not exp.startswith("=") else exp)
        checks.cell(row=r, column=3, value=act)
        checks.cell(row=r, column=4,
                    value=f'=IF(ROUND(B{r},2)=ROUND(C{r},2),"PASS","FAIL")')

    chart = BarChart(); chart.title = "Scrap % by line"; chart.style = 10
    chart.add_data(Reference(by_line, min_col=6, min_row=1, max_row=4),
                   titles_from_data=True)
    chart.set_categories(Reference(by_line, min_col=1, min_row=2, max_row=4))
    chart.y_axis.number_format = "0.0%"
    chart.height, chart.width = 7, 13
    dash.add_chart(chart, "D2")
    chart2 = BarChart(); chart2.title = "Produced units by line"; chart2.style = 10
    chart2.add_data(Reference(by_line, min_col=3, min_row=1, max_row=4),
                    titles_from_data=True)
    chart2.set_categories(Reference(by_line, min_col=1, min_row=2, max_row=4))
    chart2.height, chart2.width = 7, 13
    dash.add_chart(chart2, "D18")

    wb.active = wb["Dashboard"]
    wb.save(path)


def main():
    clean_seed = make_clean_rows()
    messy = make_messy(clean_seed)
    clean, rejects = clean_rows(messy)
    gt = ground_truth(clean, rejects, len(messy))
    os.makedirs(os.path.join(HERE, "data"), exist_ok=True)
    with open(os.path.join(HERE, "data", "messy_production.csv"), "w", newline="") as f:
        w = csv.DictWriter(f, fieldnames=FIELDS); w.writeheader(); w.writerows(messy)
    with open(os.path.join(HERE, "data", "clean_production.csv"), "w", newline="") as f:
        w = csv.DictWriter(f, fieldnames=FIELDS); w.writeheader(); w.writerows(clean)
    with open(os.path.join(HERE, "data", "ground_truth.json"), "w") as f:
        json.dump(gt, f, indent=2)
    build_workbook(clean, rejects, gt,
                   os.path.join(HERE, "manufacturing-dashboard.xlsx"))
    print(json.dumps(gt, indent=2))


if __name__ == "__main__":
    main()
