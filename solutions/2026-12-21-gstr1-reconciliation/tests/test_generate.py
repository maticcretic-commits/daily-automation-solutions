"""Recalc the workbook in LibreOffice and compare against ground truth."""
import json, subprocess, sys
from pathlib import Path
from openpyxl import load_workbook

HERE = Path(__file__).parent.parent
GT = json.loads((HERE / "data" / "ground_truth.json").read_text())

def recalculated():
    out = HERE / "recalc-out"; out.mkdir(exist_ok=True)
    subprocess.run(["soffice", "--headless", "--convert-to", "xlsx", "--outdir", str(out),
                    str(HERE / "gstr1-reconciliation.xlsx")],
                   check=True, capture_output=True, timeout=180)
    return load_workbook(out / "gstr1-reconciliation.xlsx", data_only=True)

def test_all():
    wb = recalculated()
    # no formula errors anywhere
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                assert not (isinstance(c.value, str) and c.value.startswith("#")), (ws.title, c.coordinate, c.value)
    checks = wb["Checks"]
    results = [checks.cell(row=i, column=3).value for i in range(2, 9)]
    assert results == ["PASS"] * 7, results
    dash = wb["Dashboard"]
    assert dash["B3"].value == GT["books_taxable"], dash["B3"].value
    assert dash["B4"].value == GT["gstr1_taxable"], dash["B4"].value
    assert dash["B6"].value == GT["matched"]
    assert dash["B7"].value == GT["missing_in_gstr1"]
    assert dash["B8"].value == GT["only_in_gstr1"]
    assert dash["B9"].value == GT["amount_mismatch"]
    assert dash["B11"].value == GT["credit_notes_missing"]
    assert dash["B12"].value == GT["advances_open"]
    summ = wb["Summary"]
    assert summ["B7"].value == GT["matched"] + GT["amount_mismatch"] + GT["missing_in_gstr1"] + GT["only_in_gstr1"]
    print("ALL TESTS PASS", GT)

if __name__ == "__main__":
    test_all()
