"""Verify dpdp-ropa-register.xlsx: formulas recalculate (LibreOffice headless)
to the independent Python ground truth in data/ground_truth.json."""
import json, shutil, subprocess, sys
from pathlib import Path

HERE = Path(__file__).parent.parent
sys.path.insert(0, str(HERE))

from openpyxl import load_workbook  # noqa: E402


def recalculated():
    out = HERE / "recalc-out"
    out.mkdir(exist_ok=True)
    subprocess.run(["soffice", "--headless", "--convert-to", "xlsx",
                    "--outdir", str(out), str(HERE / "dpdp-ropa-register.xlsx")],
                   check=True, capture_output=True, timeout=180)
    return load_workbook(out / "dpdp-ropa-register.xlsx", data_only=True)


def test_workbook_matches_ground_truth():
    import generate
    generate.main()
    gt = json.loads((HERE / "data" / "ground_truth.json").read_text())
    wb = recalculated()
    dash = wb["Dashboard"]
    got = {
        "activities": dash["B5"].value,
        "high_risk": dash["B6"].value,
        "missing_basis": dash["B7"].value,
        "review_overdue": dash["B8"].value,
        "cross_border": dash["B9"].value,
        "flows": dash["B10"].value,
        "flows_unencrypted": dash["B11"].value,
        "processors": dash["B12"].value,
        "processors_no_dpa": dash["B13"].value,
        "processors_dpa_expired": dash["B14"].value,
        "rights_total": dash["B15"].value,
        "rights_open": dash["B16"].value,
        "rights_overdue": dash["B17"].value,
    }
    for key, value in got.items():
        assert value == gt[key], f"{key}: workbook {value} != ground truth {gt[key]}"
    checks = wb["Checks"]
    for row in range(3, 8):
        assert checks.cell(row=row, column=2).value == "PASS", f"check row {row} failed"
    # No formula errors anywhere (error tokens are longer than a lone '#').
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                assert not (isinstance(v, str) and len(v) > 1 and v.startswith("#")), \
                    f"formula error {v} at {ws.title}!{c.coordinate}"
    shutil.rmtree(HERE / "recalc-out", ignore_errors=True)
