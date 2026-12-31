#!/usr/bin/env python3
"""Verify cleaning, identities and workbook formulas. Run: python3 tests/test_generate.py"""
import json, os, sys
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import generate as g
from openpyxl import load_workbook

HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

def main():
    clean_seed = g.make_clean_rows()
    messy = g.make_messy(clean_seed)
    clean, rejects = g.clean_rows(messy)
    gt = g.ground_truth(clean, rejects, len(messy))

    assert len(clean) + len(rejects) == len(messy), "rows lost in cleaning"
    assert gt["duplicate_rejects"] >= 18, gt
    assert all(r["good_units"] + r["scrap_units"] == r["produced_units"] for r in clean)
    assert all(r["line"] in g.LINES for r in clean)
    assert gt["produced"] == gt["good"] + gt["scrap"]
    assert sum(v["produced"] for v in gt["by_line"].values()) == gt["produced"]
    assert sum(gt["scrap_pareto"].values()) == gt["scrap"]
    # The story the dashboard must show: Line 3 is the scrap problem.
    assert gt["by_line"]["Line 3"]["scrap_pct"] > gt["by_line"]["Line 1"]["scrap_pct"]

    saved = json.load(open(os.path.join(HERE, "data", "ground_truth.json")))
    assert saved == gt, "ground_truth.json stale - rerun generate.py"

    wb = load_workbook(os.path.join(HERE, "manufacturing-dashboard.xlsx"))
    assert wb.sheetnames == ["Guide", "Dashboard", "Production", "By_Line",
                             "By_Product", "By_Month", "Scrap_Pareto",
                             "Rejects_Log", "Checks"], wb.sheetnames
    dash = wb["Dashboard"]
    for cell in ["B2", "B3", "B4", "B5", "B6", "B9", "B12"]:
        assert str(dash[cell].value).startswith("="), f"Dashboard {cell} not a formula"
    prod = wb["Production"]
    assert prod.max_row == len(clean) + 1
    assert str(prod["L2"].value).startswith("=TEXT")
    assert wb["Rejects_Log"].max_row == len(rejects) + 1
    checks = wb["Checks"]
    assert checks.max_row == 8
    for r in range(2, 9):
        assert "PASS" in str(checks.cell(row=r, column=4).value)
    print(f"ALL TESTS PASS: {len(messy)} messy -> {len(clean)} clean + "
          f"{len(rejects)} rejects; produced {gt['produced']:,}, "
          f"scrap {gt['scrap_pct']}%, attainment {gt['attainment_pct']}%")

if __name__ == "__main__":
    main()
