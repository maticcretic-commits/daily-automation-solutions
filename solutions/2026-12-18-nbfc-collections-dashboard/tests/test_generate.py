"""Verify nbfc-collections-dashboard.xlsx: LibreOffice recalc matches the
independent Python ground truth; all checks PASS; no formula errors."""
import json, shutil, subprocess, sys
from pathlib import Path

HERE = Path(__file__).parent.parent
sys.path.insert(0, str(HERE))
from openpyxl import load_workbook  # noqa: E402


def recalculated():
    out = HERE / "recalc-out"; out.mkdir(exist_ok=True)
    subprocess.run(["soffice", "--headless", "--convert-to", "xlsx",
                    "--outdir", str(out), str(HERE / "nbfc-collections-dashboard.xlsx")],
                   check=True, capture_output=True, timeout=180)
    return load_workbook(out / "nbfc-collections-dashboard.xlsx", data_only=True)


def test_workbook_matches_ground_truth():
    import make_data, generate
    make_data.main(); generate.main()
    gt = json.loads((HERE / "data" / "ground_truth.json").read_text())
    wb = recalculated()
    db = wb["Dashboard"]
    assert db["B2"].value == gt["accounts"]
    assert abs(db["B3"].value - gt["outstanding"]) < 1
    assert abs(db["B4"].value - gt["overdue"]) < 1
    assert db["B5"].value == gt["delinquent"]
    assert abs(db["B6"].value - gt["par30_outstanding"]) < 1
    assert abs(db["B7"].value - gt["par30_pct"]) < 1e-6
    assert db["B8"].value == gt["npa_accounts"]
    assert abs(db["B9"].value - gt["npa_outstanding"]) < 1
    assert abs(db["B10"].value - gt["gnpa_pct"]) < 1e-6
    assert db["B11"].value == gt["broken_ptp"]
    bk = wb["Buckets"]
    for i, b in enumerate(["Current", "1-30", "31-60", "61-90", "90+"]):
        assert bk.cell(row=2 + i, column=2).value == gt["buckets"][b]["accounts"], b
        assert abs(bk.cell(row=2 + i, column=3).value - gt["buckets"][b]["outstanding"]) < 1, b
        assert abs(bk.cell(row=2 + i, column=4).value - gt["buckets"][b]["overdue"]) < 1, b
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
