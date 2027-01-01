import json, os, sys
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import generate as g

def test_cleaning_reconciles():
    clean0 = g.make_clean_rows(); messy = g.make_messy(clean0)
    clean, rejects = g.clean_rows(messy)
    assert len(clean) + len(rejects) == len(messy)
    assert len(rejects) == 35  # 18 dup + 6 blank amt + 4 bad date + 4 negative + 3 blank client
    assert all(r["amount_inr"] > 0 for r in clean)

def test_ground_truth_ties():
    clean0 = g.make_clean_rows(); messy = g.make_messy(clean0)
    clean, rejects = g.clean_rows(messy)
    gt = g.ground_truth(clean, messy, rejects)
    assert abs(sum(gt["by_month_inr"].values()) - gt["total_collected_inr"]) < 0.05
    assert abs(sum(gt["by_client_inr"].values()) - gt["total_collected_inr"]) < 0.05
    assert abs(sum(gt["by_method_inr"].values()) - gt["total_collected_inr"]) < 0.05

def test_workbook_formulas():
    from openpyxl import load_workbook
    here = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    wb = load_workbook(os.path.join(here, "payment-recap.xlsx"))
    assert wb.sheetnames == ["Guide", "Dashboard", "Payments", "Monthly_Recap",
                             "By_Client", "By_Method", "Rejects_Log", "Checks"]
    assert str(wb["Monthly_Recap"]["C2"].value).startswith("=SUMIF")
    assert str(wb["Checks"]["D2"].value).startswith("=IF")

if __name__ == "__main__":
    test_cleaning_reconciles(); test_ground_truth_ties(); test_workbook_formulas()
    print("3/3 tests pass")
