import json, subprocess, sys
from pathlib import Path
ROOT = Path(__file__).parent.parent

def test_workbook_and_truth():
    subprocess.run([sys.executable, str(ROOT / "generate.py")], check=True,
                   capture_output=True, text=True)
    gt = json.loads((ROOT / "data" / "ground_truth.json").read_text())
    assert gt["receivables"]["count"] == 180 and gt["payables"]["count"] == 140
    assert abs(gt["net_position"] - (gt["receivables"]["outstanding"]
                                     - gt["payables"]["outstanding"])) < 0.01
    from openpyxl import load_workbook
    wb = load_workbook(ROOT / "multi-company-mis.xlsx")
    assert wb.sheetnames == ["Guide", "Receivables", "Payables", "Company_MIS",
                             "Ageing", "Dashboard", "Checks"]
    # summary cells are live formulas, not pasted values
    assert str(wb["Company_MIS"]["B2"].value).startswith("=SUMIFS")
    assert str(wb["Ageing"]["B2"].value).startswith("=SUMIFS")
    assert str(wb["Receivables"]["K2"].value).startswith("=")
    assert wb["Checks"]["D10"].value.startswith("=IF")
