"""Recalc the workbook in LibreOffice and compare against ground truth."""
import json, subprocess
from pathlib import Path
from openpyxl import load_workbook

HERE = Path(__file__).parent.parent
GT = json.loads((HERE / "data" / "ground_truth.json").read_text())

def test_all():
    out = HERE / "recalc-out"; out.mkdir(exist_ok=True)
    subprocess.run(["soffice", "--headless", "--convert-to", "xlsx", "--outdir", str(out),
                    str(HERE / "marketplace-settlement-reconciliation.xlsx")],
                   check=True, capture_output=True, timeout=180)
    wb = load_workbook(out / "marketplace-settlement-reconciliation.xlsx", data_only=True)
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                assert not (isinstance(c.value, str) and c.value.startswith("#")), (ws.title, c.coordinate, c.value)
    checks = wb["Checks"]
    assert [checks.cell(row=i, column=3).value for i in range(2, 9)] == ["PASS"] * 7
    d = wb["Dashboard"]
    assert d["B3"].value == GT["gross"], d["B3"].value
    assert d["B4"].value == GT["expected"], d["B4"].value
    assert d["B5"].value == GT["received"], d["B5"].value
    assert d["B6"].value == GT["matched"]
    assert d["B7"].value == GT["missing"]
    assert d["B8"].value == GT["missing_amount"]
    assert d["B9"].value == GT["unexplained"]
    assert d["B10"].value == GT["unexplained_amount"]
    assert d["B11"].value == GT["explained"]
    assert d["B12"].value == GT["only_settlement"]
    assert wb["Channel_Summary"]["B9"].value == GT["orders"] + GT["only_settlement"]
    print("ALL TESTS PASS", GT)

if __name__ == "__main__":
    test_all()
