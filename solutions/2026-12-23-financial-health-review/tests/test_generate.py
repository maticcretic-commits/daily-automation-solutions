#!/usr/bin/env python3
"""Verify the workbook: LibreOffice headless recalc vs Python ground truth."""
import json, os, subprocess, sys, tempfile
from openpyxl import load_workbook

HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, HERE)
import generate

def main():
    generate.build()
    gt = generate.ground_truth()
    # formula presence: no hard-coded ratio values
    wb = load_workbook(os.path.join(HERE, "financial-health-review.xlsx"))
    rt = wb["Ratios"]
    formulas = sum(1 for row in rt.iter_rows(min_col=2, max_col=4)
                   for c in row if isinstance(c.value, str) and c.value.startswith("="))
    assert formulas >= 57, f"only {formulas} ratio formulas"
    # recalc via LibreOffice
    with tempfile.TemporaryDirectory() as td:
        subprocess.run(["soffice", "--headless", "--convert-to", "xlsx",
                        "--outdir", td, os.path.join(HERE, "financial-health-review.xlsx")],
                       check=True, capture_output=True, timeout=120)
        calc = load_workbook(os.path.join(td, "financial-health-review.xlsx"), data_only=True)
    # no formula errors anywhere
    errs = [(s.title, c.coordinate, c.value) for s in calc.worksheets
            for row in s.iter_rows() for c in row
            if isinstance(c.value, str) and c.value.startswith("#")]
    assert not errs, f"formula errors: {errs}"
    checks = [calc["Checks"].cell(row=r, column=2).value for r in range(3, 10)]
    assert all(v == "PASS" for v in checks), f"checks: {checks}"
    # dashboard KPIs vs ground truth (FY2025)
    db = calc["Dashboard"]; g = gt["FY2025"]
    expect = {4: g["revenue"], 5: g["net_income"], 6: g["net_margin"],
              7: g["current_ratio"], 8: g["interest_coverage"], 9: g["altman_z"],
              10: g["fcf"]}
    for row, want in expect.items():
        got = db.cell(row=row, column=2).value
        assert got is not None and abs(got - want) < 1e-6, f"row {row}: {got} != {want}"
    # flags sanity for the deteriorating sample
    fl = calc["Risk Flags"]
    flags = {fl.cell(row=r, column=1).value: fl.cell(row=r, column=3).value for r in range(3, 13)}
    assert flags["Interest coverage"] == "WATCH", flags
    assert flags["Free cash flow ($000)"] == "RISK", flags
    assert flags["Altman Z''"].startswith("OK"), flags
    print(f"PASS: {formulas} ratio formulas, 7/7 checks, 7 KPIs match ground truth, "
          f"zero formula errors, flags={flags}")

if __name__ == "__main__":
    main()
