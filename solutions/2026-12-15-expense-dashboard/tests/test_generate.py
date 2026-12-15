"""Recalc-verify ExpensePulse with LibreOffice against Python ground truth."""
import csv, os, subprocess, sys, tempfile
sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
from openpyxl import load_workbook
import generate

BASE = os.path.join(os.path.dirname(__file__), "..")
def rows(name):
    with open(os.path.join(BASE, "data", name), newline="") as f: return list(csv.DictReader(f))

def recalced():
    src = generate.build(os.path.join(tempfile.mkdtemp(), "wb.xlsx"))
    outdir = tempfile.mkdtemp()
    subprocess.run(["soffice", "--headless", "--convert-to", "xlsx", "--outdir", outdir, src],
                   check=True, capture_output=True, timeout=180)
    return load_workbook(os.path.join(outdir, "wb.xlsx"), data_only=True)

def test_workbook():
    exp, bud = rows("expenses.csv"), rows("budgets.csv")
    total = sum(float(r["amount"]) for r in exp)
    budget = sum(float(r["budget"]) for r in bud)
    wb = recalced()
    d = wb["Dashboard"]
    assert abs(d["B4"].value - total) < 0.01
    assert abs(d["B5"].value - budget) < 0.01
    assert d["B10"].value == len(exp)
    focus = d["B2"].value
    assert abs(d["B7"].value - sum(float(r["amount"]) for r in exp if r["date"][:7] == focus)) < 0.01
    cat = {r[0].value: r[1].value for r in wb["Category"].iter_rows(min_row=2)}
    for c in {r["category"] for r in exp}:
        assert abs(cat[c] - sum(float(r["amount"]) for r in exp if r["category"] == c)) < 0.01
    checks = [r[3].value for r in wb["Checks"].iter_rows(min_row=2, max_row=7)]
    assert checks == ["PASS"] * 6, checks
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                v = cell.value
                assert not (isinstance(v, str) and len(v) > 1 and v.startswith("#")), (ws.title, cell.coordinate, v)

if __name__ == "__main__":
    test_workbook(); print("ALL TESTS PASS")
