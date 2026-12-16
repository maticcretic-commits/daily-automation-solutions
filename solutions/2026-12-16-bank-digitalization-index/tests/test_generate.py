"""Verify bank-digitalization-index.xlsx: LibreOffice recalc matches the
independent Python ground truth; PCA weights normalised; checks PASS."""
import json, shutil, subprocess, sys
from pathlib import Path

HERE = Path(__file__).parent.parent
sys.path.insert(0, str(HERE))
from openpyxl import load_workbook  # noqa: E402

def recalculated():
    out = HERE / "recalc-out"; out.mkdir(exist_ok=True)
    subprocess.run(["soffice", "--headless", "--convert-to", "xlsx",
                    "--outdir", str(out), str(HERE / "bank-digitalization-index.xlsx")],
                   check=True, capture_output=True, timeout=180)
    return load_workbook(out / "bank-digitalization-index.xlsx", data_only=True)

def test_workbook_matches_ground_truth():
    import generate; generate.main()
    gt = json.loads((HERE / "data" / "ground_truth.json").read_text())
    assert abs(gt["weights_norm"] - 1) < 1e-6
    assert 0 < gt["var_explained"] < 1
    wb = recalculated()
    dash = wb["Dashboard"]
    assert dash["B3"].value == gt["banks"]
    assert abs(dash["B4"].value - gt["mean_index"]) < 0.5
    assert dash["B6"].value == gt["top_bank"]
    assert dash["B8"].value == gt["bottom_bank"]
    assert dash["D4"].value == gt["top_bank"]  # top-10 table rank 1
    checks = wb["Checks"]
    for row in range(2, 7):
        assert checks.cell(row=row, column=2).value == "PASS", f"check row {row} failed"
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                assert not (isinstance(v, str) and len(v) > 1 and v.startswith("#")), \
                    f"formula error {v} at {ws.title}!{c.coordinate}"
    shutil.rmtree(HERE / "recalc-out", ignore_errors=True)
