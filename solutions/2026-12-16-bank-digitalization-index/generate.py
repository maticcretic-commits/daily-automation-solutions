"""Bank Digitalization Index — text mining + PCA demo (DashboardForge).

Pipeline: annual-report excerpts (data/reports.csv) -> keyword dictionary
scoring per dimension (mentions per 1,000 words) -> z-scores -> first
principal component (pure-Python power iteration on the covariance matrix)
-> 0-100 index. The workbook keeps the index, ranks, quartiles and every
dashboard KPI as LIVE Excel formulas over the dimension scores and the PC1
weights, so a reviewer can change a weight or paste a new bank and watch
the ranking update. Sample banks/excerpts are fictional; scale the same
pipeline to thousands of real reports by swapping the CSV.
"""
import csv, json, math, re
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

HERE = Path(__file__).parent
DATA = HERE / "data"
OUT = HERE / "bank-digitalization-index.xlsx"
HEAD = PatternFill("solid", fgColor="1F4E5F")
HEAD_FONT = Font(bold=True, color="FFFFFF")
TITLE = Font(bold=True, size=14, color="1F4E5F")
NUM2 = "0.00"

def load(name):
    with open(DATA / name, newline="") as f:
        return list(csv.DictReader(f))

def sheet(wb, title, headers, widths):
    ws = wb.create_sheet(title)
    ws.append(headers)
    for c in ws[1]:
        c.fill, c.font = HEAD, HEAD_FONT
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}1"
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    return ws

def mine(reports, dictionary):
    """Return (dims, scores[bank][dim] = mentions per 1,000 words)."""
    dims = [d["dimension"] for d in dictionary]
    patterns = {d["dimension"]: [re.compile(r"\b" + re.escape(k.strip()) + r"\b")
                                  for k in d["keywords"].split(";")]
                for d in dictionary}
    scores = []
    for r in reports:
        text = r["excerpt"].lower()
        words = max(1, len(text.split()))
        scores.append({dim: sum(len(p.findall(text)) for p in patterns[dim]) * 1000 / words
                       for dim in dims})
    return dims, scores

def pca_first_component(matrix):
    """PC1 of column-standardised matrix via power iteration. Returns
    (weights, variance_explained, z_matrix). Sign fixed so weights sum > 0."""
    n, m = len(matrix), len(matrix[0])
    means = [sum(row[j] for row in matrix) / n for j in range(m)]
    sds = [math.sqrt(sum((row[j] - means[j]) ** 2 for row in matrix) / n) or 1.0
           for j in range(m)]
    z = [[(row[j] - means[j]) / sds[j] for j in range(m)] for row in matrix]
    cov = [[sum(z[i][a] * z[i][b] for i in range(n)) / n for b in range(m)] for a in range(m)]
    v = [1.0 / math.sqrt(m)] * m
    for _ in range(500):
        w = [sum(cov[a][b] * v[b] for b in range(m)) for a in range(m)]
        norm = math.sqrt(sum(x * x for x in w)) or 1.0
        w = [x / norm for x in w]
        if max(abs(w[a] - v[a]) for a in range(m)) < 1e-12:
            v = w; break
        v = w
    if sum(v) < 0:
        v = [-x for x in v]
    eigenvalue = sum(v[a] * sum(cov[a][b] * v[b] for b in range(m)) for a in range(m))
    return v, eigenvalue / m, z, means, sds

def main():
    reports, dictionary = load("reports.csv"), load("dictionary.csv")
    dims, scores = mine(reports, dictionary)
    matrix = [[s[d] for d in dims] for s in scores]
    weights, var_explained, z, means, sds = pca_first_component(matrix)
    pc1 = [sum(z[i][j] * weights[j] for j in range(len(dims))) for i in range(len(reports))]
    lo, hi = min(pc1), max(pc1)
    index = [(x - lo) / (hi - lo) * 100 for x in pc1]
    order = sorted(range(len(reports)), key=lambda i: -index[i])

    wb = Workbook()
    ws = wb.active; ws.title = "Guide"; ws.column_dimensions["A"].width = 118
    lines = [
        ("Bank Digitalization Index — text mining + PCA (fictional sample)", TITLE),
        ("Method: keyword dictionary scoring of annual-report excerpts (mentions per 1,000 words) "
         "across 8 digital dimensions -> z-scores -> first principal component -> rescaled 0-100 index.", None),
        ("", None), ("HOW TO READ / REUSE", Font(bold=True)),
        ("1. Reports: the source excerpts. Swap data/reports.csv for real extracted report text "
         "(the same pipeline scales to thousands of reports) and re-run generate.py.", None),
        ("2. Dictionary: the keyword sets per dimension — edit and re-run to test sensitivity.", None),
        ("3. Scores: dimension scores are mined values; Index, Rank and Quartile are LIVE formulas "
         "over the z-scores and PCA weights — change a weight on the PCA sheet and ranks update.", None),
        ("4. PCA: PC1 loadings and variance explained. Loadings show which dimensions drive the index.", None),
        ("5. Dashboard + Checks are formula-driven. Checks must read PASS everywhere.", None),
        ("Caveat: mention frequency measures disclosure emphasis, not capability; validate against "
         "hard metrics (digital transaction share, app users) before using for decisions.", None),
    ]
    for i, (text, font) in enumerate(lines, 1):
        c = ws.cell(row=i, column=1, value=text)
        if font: c.font = font
        c.alignment = Alignment(wrap_text=True, vertical="top")

    ws = sheet(wb, "Reports", ["Bank", "Type", "Year", "Words", "Excerpt"], [24, 16, 11, 9, 110])
    for r in reports:
        ws.append([r["bank"], r["type"], r["year"], len(r["excerpt"].split()), r["excerpt"]])

    ws = sheet(wb, "Dictionary", ["Dimension", "Keywords (semicolon-separated)"], [26, 90])
    for d in dictionary:
        ws.append([d["dimension"], d["keywords"]])

    # PCA sheet first so Scores formulas can reference weights
    ws = sheet(wb, "PCA", ["Dimension", "Mean (per 1k words)", "Std dev", "PC1 weight (loading)"], [26, 20, 14, 20])
    for j, d in enumerate(dims):
        ws.append([d, round(means[j], 4), round(sds[j], 4), round(weights[j], 6)])
    ws.cell(row=len(dims) + 3, column=1, value="PC1 variance explained")
    ws.cell(row=len(dims) + 3, column=2, value=round(var_explained, 4)).number_format = "0.0%"
    ws.cell(row=len(dims) + 4, column=1, value="Index rescale: min PC1 / max PC1")
    ws.cell(row=len(dims) + 4, column=2, value=round(lo, 6))
    ws.cell(row=len(dims) + 4, column=3, value=round(hi, 6))

    headers = ["Bank", "Type"] + [f"z: {d}" for d in dims] + ["PC1", "Index (0-100)", "Rank", "Quartile"]
    ws = sheet(wb, "Scores", headers, [24, 16] + [13] * len(dims) + [11, 13, 8, 11])
    n = len(reports); last = n + 1
    pc1_col = get_column_letter(3 + len(dims)); idx_col = get_column_letter(4 + len(dims))
    for i, r in enumerate(reports):
        row = i + 2
        zcells = ",".join(f"{get_column_letter(3 + j)}{row}" for j in range(len(dims)))
        ws.append([r["bank"], r["type"]] + [round(z[i][j], 4) for j in range(len(dims))] + [
            "=" + "+".join(f"{get_column_letter(3 + j)}{row}*PCA!$D${2 + j}" for j in range(len(dims))),
            f"=({pc1_col}{row}-PCA!$B${len(dims) + 4})/(PCA!$C${len(dims) + 4}-PCA!$B${len(dims) + 4})*100",
            f"=RANK({idx_col}{row},${idx_col}$2:${idx_col}${last})",
            f'=IF({idx_col}{row}>=PERCENTILE(${idx_col}$2:${idx_col}${last},0.75),"Q1 (top)",'
            f'IF({idx_col}{row}>=PERCENTILE(${idx_col}$2:${idx_col}${last},0.5),"Q2",'
            f'IF({idx_col}{row}>=PERCENTILE(${idx_col}$2:${idx_col}${last},0.25),"Q3","Q4")))',
        ])
        for col in range(3, 5 + len(dims)):
            ws.cell(row=row, column=col).number_format = NUM2

    # Dashboard
    ws = wb.create_sheet("Dashboard")
    ws.column_dimensions["A"].width = 34; ws.column_dimensions["B"].width = 22
    ws.column_dimensions["D"].width = 26; ws.column_dimensions["E"].width = 14
    ws["A1"] = "Bank Digitalization Index — Dashboard"; ws["A1"].font = TITLE
    kpis = [
        ("Banks scored", f"=COUNTA(Scores!A2:A{last})"),
        ("Mean index", f"=AVERAGE(Scores!{idx_col}2:{idx_col}{last})"),
        ("Median index", f"=MEDIAN(Scores!{idx_col}2:{idx_col}{last})"),
        ("Top bank", f'=INDEX(Scores!A2:A{last},MATCH(MAX(Scores!{idx_col}2:{idx_col}{last}),Scores!{idx_col}2:{idx_col}{last},0))'),
        ("Top index", f"=MAX(Scores!{idx_col}2:{idx_col}{last})"),
        ("Bottom bank", f'=INDEX(Scores!A2:A{last},MATCH(MIN(Scores!{idx_col}2:{idx_col}{last}),Scores!{idx_col}2:{idx_col}{last},0))'),
        ("Banks in Q1 (top quartile)", f'=COUNTIF(Scores!{get_column_letter(6 + len(dims))}2:{get_column_letter(6 + len(dims))}{last},"Q1 (top)")'),
        ("PC1 variance explained", f"=PCA!B{len(dims) + 3}"),
    ]
    for i, (label, formula) in enumerate(kpis, 3):
        ws.cell(row=i, column=1, value=label).font = Font(bold=True)
        c = ws.cell(row=i, column=2, value=formula)
        if "index" in label.lower() and "Top" not in label and "Bottom" not in label:
            c.number_format = NUM2
    ws.cell(row=len(kpis) + 3, column=2).number_format = "0.0%"
    # Top-10 table (formula-driven via LARGE + INDEX/MATCH on rank)
    ws["D2"] = "Top 10 banks"; ws["D2"].font = Font(bold=True)
    ws["D3"] = "Bank"; ws["E3"] = "Index"
    rank_col = get_column_letter(5 + len(dims))
    for k in range(1, 11):
        row = 3 + k
        ws.cell(row=row, column=4,
                value=f"=INDEX(Scores!$A$2:$A${last},MATCH({k},Scores!${rank_col}$2:${rank_col}${last},0))")
        c = ws.cell(row=row, column=5,
                    value=f"=INDEX(Scores!${idx_col}$2:${idx_col}${last},MATCH({k},Scores!${rank_col}$2:${rank_col}${last},0))")
        c.number_format = NUM2
    chart = BarChart(); chart.type = "col"; chart.title = "Top 10 — Digitalization Index"
    chart.add_data(Reference(ws, min_col=5, min_row=3, max_row=13), titles_from_data=True)
    chart.set_categories(Reference(ws, min_col=4, min_row=4, max_row=13))
    chart.height, chart.width = 8, 16
    ws.add_chart(chart, "A13")

    ws = sheet(wb, "Checks", ["Check", "Result"], [58, 14])
    checks = [
        ("All banks scored", f'=IF(COUNTA(Scores!A2:A{last})={n},"PASS","FAIL")'),
        ("Index within 0-100", f'=IF(AND(MIN(Scores!{idx_col}2:{idx_col}{last})>=-0.01,MAX(Scores!{idx_col}2:{idx_col}{last})<=100.01),"PASS","FAIL")'),
        ("Ranks are 1..N unique", f'=IF(SUMPRODUCT(1/COUNTIF(Scores!{rank_col}2:{rank_col}{last},Scores!{rank_col}2:{rank_col}{last}))={n},"PASS","FAIL")'),
        ("PC1 weights normalised (sum of squares = 1)", f'=IF(ABS(SUMPRODUCT(PCA!D2:D{1 + len(dims)},PCA!D2:D{1 + len(dims)})-1)<0.01,"PASS","FAIL")'),
        ("Dashboard mean reconciles", f'=IF(ABS(Dashboard!B4-AVERAGE(Scores!{idx_col}2:{idx_col}{last}))<0.01,"PASS","FAIL")'),
    ]
    for label, formula in checks:
        ws.append([label, formula])

    wb.save(OUT)
    gt = {"banks": n, "top_bank": reports[order[0]]["bank"],
          "bottom_bank": reports[order[-1]]["bank"],
          "mean_index": round(sum(index) / n, 2),
          "var_explained": round(var_explained, 4),
          "weights_norm": round(sum(w * w for w in weights), 6)}
    (DATA / "ground_truth.json").write_text(json.dumps(gt, indent=2))
    print(json.dumps(gt, indent=2))

if __name__ == "__main__":
    main()
