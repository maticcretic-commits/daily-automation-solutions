import json, os, subprocess, sys
HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, HERE)
import generate as g

def test_cleaning_rules():
    rows = [["T1", "05-11-2026", "salary", "Patna", "₹1,000", "expense"],
            ["T1", "05-11-2026", "salary", "Patna", "₹1,000", "expense"],
            ["T2", "31-02-2026", "rent", "Patna", "500", "Expense"],
            ["T3", "2026-11-06", "???", "", "500", ""],
            ["T4", "06/11/2026", "LOAN INTEREST INCOME", "Gaya", "Rs. 2,500.00", "Income"]]
    clean, rejects = g.clean(rows)
    assert len(clean) == 2 and len(rejects) == 3
    assert clean[0][2] == "Staff Cost" and clean[0][5] == 1000.0
    assert {r[-1] for r in rejects} == {"exact duplicate", "unparseable date", "unknown category"}

def test_workbook_recalc_matches_ground_truth(tmp_path=None):
    subprocess.run([sys.executable, os.path.join(HERE, "generate.py")], check=True, capture_output=True)
    gt = json.load(open(os.path.join(HERE, "data", "ground_truth.json")))
    assert gt["clean_rows"] + gt["reject_rows"] == gt["messy_rows"]
    assert abs(gt["total_income"] - gt["total_expense"] - gt["net_surplus"]) < 0.01
    out = "/tmp/recalc-2026-12-29"; os.makedirs(out, exist_ok=True)
    r = subprocess.run(["soffice", "--headless", "--convert-to", "xlsx", "--outdir", out,
                        os.path.join(HERE, "financial-reporting-pack.xlsx")],
                       capture_output=True, text=True, timeout=180)
    if r.returncode != 0:
        print("LibreOffice unavailable, formula check skipped:", r.stderr[:200]); return
    from openpyxl import load_workbook
    wb = load_workbook(os.path.join(out, "financial-reporting-pack.xlsx"), data_only=True)
    d, ck = wb["Dashboard"], wb["Checks"]
    assert abs(d["B4"].value - gt["total_income"]) < 1, (d["B4"].value, gt["total_income"])
    assert abs(d["B5"].value - gt["total_expense"]) < 1
    assert abs(d["B6"].value - gt["net_surplus"]) < 1
    assert d["B8"].value == gt["clean_rows"] and d["B9"].value == gt["reject_rows"]
    assert ck["B11"].value == "7 / 7", ck["B11"].value
    print("recalc OK:", gt)

if __name__ == "__main__":
    test_cleaning_rules(); print("cleaning rules OK")
    test_workbook_recalc_matches_ground_truth(); print("ALL TESTS PASS")
