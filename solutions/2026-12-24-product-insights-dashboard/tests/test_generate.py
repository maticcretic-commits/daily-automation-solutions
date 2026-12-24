#!/usr/bin/env python3
"""Verify: LibreOffice headless recalc vs independent Python ground truth."""
import os, subprocess, sys, tempfile
from openpyxl import load_workbook
HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, HERE)
import generate

def main():
    gt = generate.build()
    wb = load_workbook(os.path.join(HERE, "product-insights-dashboard.xlsx"))
    formulas = sum(1 for s in wb.worksheets for row in s.iter_rows()
                   for c in row if isinstance(c.value, str) and c.value.startswith("="))
    assert formulas > 3000, formulas
    with tempfile.TemporaryDirectory() as td:
        subprocess.run(["soffice", "--headless", "--convert-to", "xlsx", "--outdir", td,
                        os.path.join(HERE, "product-insights-dashboard.xlsx")],
                       check=True, capture_output=True, timeout=180)
        calc = load_workbook(os.path.join(td, "product-insights-dashboard.xlsx"), data_only=True)
    errs = [(s.title, c.coordinate, c.value) for s in calc.worksheets
            for row in s.iter_rows() for c in row
            if isinstance(c.value, str) and c.value.startswith("#")]
    assert not errs, errs[:10]
    checks = [calc["Checks"].cell(row=r, column=2).value for r in range(2, 9)]
    assert all(v == "PASS" for v in checks), checks
    db = calc["Dashboard"]
    expect = {3: gt["revenue"], 4: gt["profit"], 5: gt["margin"], 6: gt["orders"],
              7: gt["units"], 8: gt["aov"], 9: gt["discount_leakage"],
              11: gt["top_revenue"], 12: gt["abc_counts"]["A"]}
    for row, want in expect.items():
        got = db.cell(row=row, column=2).value
        assert got is not None and abs(got - want) < 0.01, f"row {row}: {got} != {want}"
    assert db.cell(row=10, column=2).value == gt["top_product"]
    bp = calc["By_Product"]
    for i, (name, p) in enumerate(gt["by_product"].items(), 2):
        assert bp.cell(row=i, column=1).value == name
        assert abs(bp.cell(row=i, column=4).value - p["revenue"]) < 0.01, name
        assert bp.cell(row=i, column=9).value in "ABC"
    print(f"PASS: {formulas} formulas, 7/7 checks, 9 KPIs + 12 product rows match "
          f"ground truth, zero formula errors; revenue INR {gt['revenue']:,.0f}, "
          f"top {gt['top_product']}, ABC {gt['abc_counts']}")

if __name__ == "__main__":
    main()
