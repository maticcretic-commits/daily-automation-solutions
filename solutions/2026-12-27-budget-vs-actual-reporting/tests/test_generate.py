import json, os, sys
sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
import generate
from openpyxl import load_workbook

HERE = os.path.join(os.path.dirname(__file__), "..")

def test_ground_truth_consistency():
    g = generate.ground_truth()
    assert g["rows"] == 120
    assert g["ebitda_actual"] == g["revenue_actual"] - g["cogs_actual"] - g["opex_actual"]
    assert 0 < g["gross_margin_pct"] < 1
    assert g["best_month"] in generate.MONTHS
    assert sum(g["monthly_revenue_actual"]) == g["revenue_actual"]

def test_workbook_structure_and_formulas(tmp_path):
    out = str(tmp_path / "m.xlsx")
    generate.build(out)
    wb = load_workbook(out)
    assert wb.sheetnames == ["Guide", "Raw_Data", "Monthly_PL", "By_Category",
                             "Dashboard", "Checks"]
    assert str(wb["Raw_Data"]["F2"].value).startswith("=IF")
    assert str(wb["Monthly_PL"]["C2"].value).startswith("=SUMIFS")
    assert str(wb["By_Category"]["G2"].value).startswith("=IF")
    assert str(wb["Dashboard"]["B3"].value).startswith("=")
    checks = [wb["Checks"][f"B{r}"].value for r in range(2, 9)]
    assert all(str(c).startswith("=IF") for c in checks)
    assert len(wb["Dashboard"]._charts) == 2

def test_saved_ground_truth_matches():
    with open(os.path.join(HERE, "data", "ground_truth.json")) as f:
        saved = json.load(f)
    g = generate.ground_truth()
    assert saved["revenue_actual"] == g["revenue_actual"]
    assert saved["ebitda_actual"] == g["ebitda_actual"]
