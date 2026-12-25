import json, os, sys
sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
import generate
from openpyxl import load_workbook

HERE = os.path.join(os.path.dirname(__file__), "..")

def test_ground_truth_key_values():
    g = generate.ground_truth()
    assert g["closing"] == [663, 1030, 1546, 2256, 3180, 4344]
    assert abs(g["revenue"][5] - 3004.7846) < 0.01
    assert abs(g["ebitda"][5] - 1005.732) < 0.01
    assert abs(g["cash"][5] - 1483.6947) < 0.01
    assert abs(g["ltv_cac"][5] - 9.5086) < 0.001
    assert g["ebitda"][2] < 0 < g["ebitda"][3]  # turns positive FY2026E

def test_workbook_structure_and_formulas(tmp_path):
    out = str(tmp_path / "m.xlsx")
    generate.build(out)
    wb = load_workbook(out)
    assert wb.sheetnames == ["Guide", "Assumptions", "Revenue", "Costs",
                             "P&L_CashFlow", "UnitEconomics", "Dashboard", "Checks"]
    assert str(wb["Revenue"]["G4"].value).startswith("=")
    assert str(wb["P&L_CashFlow"]["G17"].value).startswith("=")
    assert str(wb["Dashboard"]["C3"].value).startswith("=")
    checks = [wb["Checks"][f"B{r}"].value for r in range(2, 9)]
    assert all(str(c).startswith("=IF") for c in checks)
    assert len(wb["Dashboard"]._charts) == 2

def test_saved_ground_truth_matches():
    with open(os.path.join(HERE, "data", "ground_truth.json")) as f:
        saved = json.load(f)
    g = generate.ground_truth()
    assert saved["revenue"] == g["revenue"]
    assert saved["cash"] == g["cash"]
