#!/usr/bin/env python3
"""Verify cleaning, stock identity, ground truth and workbook structure."""
import csv, json, os, sys
sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
import generate as g

HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def test_cleaning():
    opening, messy = g.make_messy()
    moves, rejects = g.clean(messy)
    assert len(moves) + len(rejects) == len(messy)
    assert sum(1 for r in rejects if r[-1] == "exact duplicate") == 18
    assert all(m[2] in g.SKU_MAP and m[3] in g.WAREHOUSES for m in moves)
    assert len({tuple(m) for m in moves}) == len(moves)  # no duplicates survive


def test_stock_identity_and_ground_truth():
    opening, messy = g.make_messy()
    moves, rejects = g.clean(messy)
    rows = g.stock_rows(opening, moves)
    assert len(rows) == 120
    for r in rows:
        assert r["closing"] == r["opening"] + r["receipt"] + r["return"] + r["adjustment"] - r["issue"]
        assert r["closing"] >= 0
    with open(os.path.join(HERE, "data", "ground_truth.json")) as f:
        gt = json.load(f)
    assert gt["closing_units"] == sum(r["closing"] for r in rows)
    assert gt["stock_value_inr"] == sum(r["value"] for r in rows)
    assert sum(gt["by_warehouse_value"].values()) == gt["stock_value_inr"]
    assert sum(gt["by_category_value"].values()) == gt["stock_value_inr"]
    with open(os.path.join(HERE, "data", "clean_movements.csv")) as f:
        assert sum(1 for _ in csv.reader(f)) - 1 == gt["clean_rows"]


def test_workbook_formulas():
    from openpyxl import load_workbook
    wb = load_workbook(os.path.join(HERE, "inventory-mis.xlsx"))
    assert wb.sheetnames == ["Guide", "Dashboard", "Stock_MIS", "Movements",
                             "By_Warehouse", "By_Category", "Reorder_Queue",
                             "Rejects_Log", "Checks"]
    sm = wb["Stock_MIS"]
    assert "SUMIFS" in sm["H2"].value and "Movements" in sm["H2"].value
    assert sm["L2"].value == "=G2+H2+I2+J2-K2"
    assert wb["Checks"].max_row == 8  # header + 7 checks
    assert all("PASS" in wb["Checks"].cell(row=i, column=3).value for i in range(2, 9))


if __name__ == "__main__":
    test_cleaning(); test_stock_identity_and_ground_truth(); test_workbook_formulas()
    print("3/3 tests PASS")
