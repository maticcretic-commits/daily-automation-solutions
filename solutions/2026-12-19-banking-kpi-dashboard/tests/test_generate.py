import json, subprocess, sys
from pathlib import Path
HERE=Path(__file__).parent.parent
def test_ground_truth():
    gt=json.loads((HERE/"data/ground_truth.json").read_text())
    assert gt["loan_count"]==360 and gt["deposit_count"]==600
    assert abs(gt["casa_ratio"]-54.51)<0.05 and abs(gt["cd_ratio"]-64.95)<0.05
    assert abs(gt["gnpa_ratio"]-6.11)<0.05 and gt["npa_accounts"]==31
def test_workbook_formulas():
    from openpyxl import load_workbook
    wb=load_workbook(HERE/"banking-kpi-dashboard.xlsx")
    assert wb.sheetnames==["Guide","Loans","Deposits","Branch_KPIs","Product_KPIs","Dashboard","Checks"]
    assert str(wb["Loans"]["H2"].value).startswith("=IF")
    assert str(wb["Dashboard"]["A5"].value).startswith("=SUM(Loans!")
    assert all(str(wb["Checks"].cell(row=r,column=4).value).startswith("=IF") for r in range(2,9))
if __name__=="__main__":
    test_ground_truth(); test_workbook_formulas(); print("2/2 tests PASS")
