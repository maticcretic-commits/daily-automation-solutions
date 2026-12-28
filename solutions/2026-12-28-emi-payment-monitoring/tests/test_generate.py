import json, os, subprocess, sys, tempfile
sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
import generate
from openpyxl import load_workbook

HERE = os.path.join(os.path.dirname(__file__), "..")

def _build():
    generate.main()
    with open(os.path.join(HERE, "data", "ground_truth.json")) as f:
        return json.load(f)

def test_ground_truth_consistency():
    gt = _build()
    assert gt["loans"] == 80
    assert sum(gt["buckets"].values()) == 80
    assert 0 < gt["collection_efficiency"] < 1
    assert gt["overdue_count"] > 0 and gt["due_next_7_count"] > 0
    assert sum(gt["branch_overdue_emi"].values()) == gt["overdue_emi"]

def test_workbook_structure_and_formulas():
    _build()
    wb = load_workbook(os.path.join(HERE, "emi-payment-monitoring.xlsx"))
    assert wb.sheetnames == ["Guide", "Dashboard", "Loan_Book", "Reminder_Queue",
                             "By_Branch", "By_Bucket", "Checks"]
    lb = wb["Loan_Book"]
    for col in "JKLMN":
        assert str(lb[f"{col}2"].value).startswith("="), col
    assert "SUMIFS" in str(wb["By_Branch"]["E2"].value)
    assert "COUNTIF" in str(wb["By_Bucket"]["B2"].value)
    assert len(wb["Dashboard"]._charts) == 2
    # Reminder queue links back to Loan_Book, never hard-typed amounts.
    assert str(wb["Reminder_Queue"]["E2"].value).startswith("=Loan_Book!")

def test_libreoffice_recalc_matches_ground_truth():
    gt = _build()
    src = os.path.join(HERE, "emi-payment-monitoring.xlsx")
    with tempfile.TemporaryDirectory() as td:
        subprocess.run(["soffice", "--headless", "--convert-to", "xlsx",
                        "--outdir", td, src], check=True, capture_output=True, timeout=180)
        wb = load_workbook(os.path.join(td, "emi-payment-monitoring.xlsx"), data_only=True)
    d = wb["Dashboard"]
    assert d["B4"].value == gt["loans"]
    assert d["B5"].value == gt["outstanding"]
    assert d["B6"].value == gt["emi_total"]
    assert d["B7"].value == gt["demand_raised"]
    assert d["B8"].value == gt["emi_collected"]
    assert abs(d["B9"].value - gt["collection_efficiency"]) < 1e-6
    assert d["B10"].value == gt["overdue_count"]
    assert d["B11"].value == gt["overdue_emi"]
    assert d["B13"].value == gt["due_next_7_count"]
    assert d["B14"].value == gt["due_next_7_emi"]
    assert wb["Checks"]["B10"].value == "7/7 PASS"
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                v = cell.value
                assert not (isinstance(v, str) and v.startswith("#")), (ws.title, cell.coordinate, v)
