"""Tests: regenerate, recalc with LibreOffice headless, compare cached values
against independent Python ground truth (data/ground_truth.json)."""
import json, subprocess, sys
from pathlib import Path

import pytest
from openpyxl import load_workbook

HERE = Path(__file__).parent.parent
GT = json.loads((HERE / "data" / "ground_truth.json").read_text())


@pytest.fixture(scope="module")
def recalculated(tmp_path_factory):
    subprocess.run([sys.executable, str(HERE / "make_data.py")], check=True, capture_output=True)
    subprocess.run([sys.executable, str(HERE / "generate.py")], check=True, capture_output=True)
    out = tmp_path_factory.mktemp("lo")
    subprocess.run(["soffice", "--headless", "--convert-to", "xlsx",
                    "--outdir", str(out), str(HERE / "rental-partner-accounting.xlsx")],
                   check=True, capture_output=True, timeout=180)
    return load_workbook(out / "rental-partner-accounting.xlsx", data_only=True)


def test_sheets_exist(recalculated):
    assert recalculated.sheetnames == ["Guide", "Raw_Units", "Raw_Collections", "Raw_RentDue",
                                       "Raw_Expenses", "Raw_PartnerTxns", "Monthly_PnL",
                                       "Occupancy", "Arrears", "Partner_Balances",
                                       "Checks", "Dashboard"]


def test_monthly_pnl_totals(recalculated):
    ws = recalculated["Monthly_PnL"]          # TOTAL row = 8 (6 months + header)
    assert ws["B8"].value == GT["total_due"]
    assert ws["C8"].value == GT["total_collected"]
    assert ws["E8"].value == GT["total_outstanding"]
    assert ws["F8"].value == GT["total_expenses"]
    assert ws["G8"].value == GT["net_profit"]
    assert abs(ws["D8"].value - GT["collection_pct"]) < 1e-6


def test_monthly_rows(recalculated):
    ws = recalculated["Monthly_PnL"]
    for i, m in enumerate(sorted(GT["monthly"]), 2):
        assert ws.cell(row=i, column=2).value == GT["monthly"][m]["due"]
        assert ws.cell(row=i, column=3).value == GT["monthly"][m]["collected"]
        assert ws.cell(row=i, column=6).value == GT["monthly"][m]["expenses"]


def test_occupancy(recalculated):
    ws = recalculated["Occupancy"]            # TOTAL row = 5 (3 properties + header)
    assert ws["B5"].value == GT["units"]
    assert ws["C5"].value == GT["occupied"]
    assert ws["D5"].value == GT["vacant"]


def test_arrears(recalculated):
    ws = recalculated["Arrears"]              # TOTAL row = 23 (21 occupied + header)
    assert ws["F23"].value == GT["total_outstanding"]
    assert ws["G23"].value == GT["arrears_units"]


def test_partner_balances(recalculated):
    ws = recalculated["Partner_Balances"]
    for i, name in enumerate(["Partner A", "Partner B", "Partner C"], 2):
        p = GT["partners"][name]
        assert ws.cell(row=i, column=3).value == p["capital"]
        assert ws.cell(row=i, column=5).value == p["drawings"]
        expected = p["capital"] + p["share"] * GT["net_profit"] - p["drawings"]
        assert abs(ws.cell(row=i, column=6).value - expected) < 0.01


def test_all_checks_pass(recalculated):
    ws = recalculated["Checks"]
    results = [ws.cell(row=i, column=5).value for i in range(2, 12)]
    assert results == ["PASS"] * 10


def test_dashboard_kpis(recalculated):
    ws = recalculated["Dashboard"]
    assert ws["B5"].value == GT["total_due"]
    assert ws["B8"].value == GT["total_outstanding"]
    assert ws["B12"].value == GT["net_profit"]
    assert ws["D11"].value == "10 / 10"


def test_no_formula_errors(recalculated):
    for ws in recalculated.worksheets:
        for row in ws.iter_rows():
            for c in row:
                assert not (isinstance(c.value, str) and c.value.startswith("#") and len(c.value) > 1), \
                    f"{ws.title}!{c.coordinate} = {c.value}"


def test_formulas_are_live():
    wb = load_workbook(HERE / "rental-partner-accounting.xlsx")
    assert str(wb["Raw_RentDue"]["F2"].value).startswith("=SUMIFS")
    assert str(wb["Monthly_PnL"]["C2"].value).startswith("=SUMIFS")
    assert str(wb["Partner_Balances"]["D2"].value).startswith("=")
    assert len(wb["Dashboard"]._charts) == 3
