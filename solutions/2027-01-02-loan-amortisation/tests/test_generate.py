import os, sys
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import generate as g

def test_schedule_closes_to_zero():
    loans = g.make_loans(); sched = g.schedule_rows(loans)
    assert len(sched) == sum(l["tenure_months"] for l in loans)
    for ln in loans:
        rows = [r for r in sched if r["loan_id"] == ln["loan_id"]]
        assert rows[-1]["closing"] == 0
        assert abs(sum(r["principal_paid"] for r in rows)
                   - ln["principal_inr"]) < 0.01

def test_ground_truth_ties():
    loans = g.make_loans(); sched = g.schedule_rows(loans)
    gt = g.ground_truth(loans, sched)
    assert abs(gt["total_payable_inr"]
               - gt["total_principal_inr"] - gt["total_interest_inr"]) < 0.05
    assert abs(sum(gt["by_month_cashflow_inr"].values())
               - gt["total_payable_inr"]) < 0.05
    assert abs(sum(gt["by_product_principal_inr"].values())
               - gt["total_principal_inr"]) < 0.05
    assert gt["final_closing_total_inr"] == 0

def test_workbook_formulas():
    from openpyxl import load_workbook
    here = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    wb = load_workbook(os.path.join(here, "loan-amortisation.xlsx"))
    assert wb.sheetnames == ["Guide", "Dashboard", "Loans", "Schedule",
                             "Monthly_Cashflow", "By_Product", "By_Branch",
                             "Checks"]
    assert str(wb["Loans"]["H2"].value).startswith("=ROUND(IF")
    assert str(wb["Schedule"]["F2"].value).startswith("=ROUND")
    assert str(wb["Checks"]["D2"].value).startswith("=IF")

if __name__ == "__main__":
    test_schedule_closes_to_zero(); test_ground_truth_ties()
    test_workbook_formulas()
    print("3/3 tests pass")
