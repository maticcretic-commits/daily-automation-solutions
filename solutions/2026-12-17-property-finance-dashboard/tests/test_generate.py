"""Verify property-finance-dashboard.xlsx: LibreOffice recalc matches the
independent Python ground truth; all checks PASS; no formula errors."""
import json, shutil, subprocess, sys
from pathlib import Path

HERE = Path(__file__).parent.parent
sys.path.insert(0, str(HERE))
from openpyxl import load_workbook  # noqa: E402


def recalculated():
    out = HERE / "recalc-out"; out.mkdir(exist_ok=True)
    subprocess.run(["soffice", "--headless", "--convert-to", "xlsx",
                    "--outdir", str(out), str(HERE / "property-finance-dashboard.xlsx")],
                   check=True, capture_output=True, timeout=180)
    return load_workbook(out / "property-finance-dashboard.xlsx", data_only=True)


def test_workbook_matches_ground_truth():
    import make_data, generate
    make_data.main(); generate.main()
    gt = json.loads((HERE / "data" / "ground_truth.json").read_text())
    assert abs(sum(gt["buckets"].values()) - gt["outstanding"]) < 0.05
    wb = recalculated()
    db = wb["Dashboard"]
    assert db["B2"].value == gt["units"]
    assert db["B3"].value == gt["occupied"]
    assert abs(db["B4"].value - gt["occupancy"]) < 1e-6
    assert abs(db["B5"].value - gt["monthly_rent"]) < 1
    assert abs(db["B6"].value - gt["monthly_cam"]) < 1
    assert abs(db["B9"].value - gt["deposits"]) < 1
    assert abs(db["B10"].value - gt["billed"]) < 1
    assert abs(db["B12"].value - gt["outstanding"]) < 1
    assert abs(db["B13"].value - gt["collection_rate"]) < 1e-6
    assert db["B15"].value == gt["expiring_90"]
    assert abs(db["B16"].value - gt["rent_at_risk_90"]) < 1
    assert db["B17"].value == gt["expired"]
    ar = wb["Arrears"]
    for i, b in enumerate(["0-30", "31-60", "61-90", "90+"]):
        assert abs(ar.cell(row=3 + i, column=2).value - gt["buckets"][b]) < 1, b
    checks = wb["Checks"]
    for row in range(2, 9):
        assert checks.cell(row=row, column=2).value == "PASS", f"check row {row} failed"
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                assert not (isinstance(v, str) and len(v) > 1 and v.startswith("#")), \
                    f"formula error {v} at {ws.title}!{c.coordinate}"
    shutil.rmtree(HERE / "recalc-out", ignore_errors=True)
