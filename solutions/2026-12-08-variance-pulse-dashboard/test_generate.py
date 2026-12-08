#!/usr/bin/env python3
"""Tests for VariancePulse. Run: python3 -m unittest test_generate -v

The recalc tests use LibreOffice headless to recompute the workbook and
compare every formula-driven figure against an independent Python ground
truth computed from the shipped CSVs.
"""

import csv
import hashlib
import re
import shutil
import subprocess
import unittest
from datetime import date
from pathlib import Path

import openpyxl

HERE = Path(__file__).resolve().parent
DATA = HERE / "data"
XLSX = HERE / "variance-pulse.xlsx"
AS_OF = date(2026, 9, 30)
RECALC_DIR = HERE / "recalc_tmp"


def read_csv(name):
    with open(DATA / name, newline="") as f:
        return list(csv.DictReader(f))


def ground_truth():
    ledger = read_csv("transactions.csv")
    budget = read_csv("budget.csv")
    recv = read_csv("receivables.csv")
    months = sorted({r["date"][:7] for r in ledger})
    monthly = {}
    for m in months:
        inc = sum(float(r["amount"]) for r in ledger if r["date"][:7] == m and r["type"] == "Income")
        exp = sum(float(r["amount"]) for r in ledger if r["date"][:7] == m and r["type"] == "Expense")
        binc = sum(float(r["amount"]) for r in budget if r["month"] == m and r["type"] == "Income")
        bexp = sum(float(r["amount"]) for r in budget if r["month"] == m and r["type"] == "Expense")
        monthly[m] = {"income": inc, "expense": exp, "net": inc - exp,
                      "b_income": binc, "b_expense": bexp, "b_net": binc - bexp,
                      "variance": (inc - exp) - (binc - bexp)}
    cats = {}
    for r in ledger:
        cats[r["category"]] = cats.get(r["category"], 0.0) + float(r["amount"])
    bcats = {}
    for r in budget:
        bcats[r["category"]] = bcats.get(r["category"], 0.0) + float(r["amount"])
    buckets = {"Current": 0.0, "1-30": 0.0, "31-60": 0.0, "61-90": 0.0, "90+": 0.0, "Settled": 0.0}
    for r in recv:
        out = float(r["amount"]) - float(r["received"])
        if out <= 0:
            buckets["Settled"] += 0.0
            continue
        age = (AS_OF - date.fromisoformat(r["due_date"])).days
        if age <= 0:
            buckets["Current"] += out
        elif age <= 30:
            buckets["1-30"] += out
        elif age <= 60:
            buckets["31-60"] += out
        elif age <= 90:
            buckets["61-90"] += out
        else:
            buckets["90+"] += out
    return {"monthly": monthly, "cats": cats, "bcats": bcats, "buckets": buckets,
            "ledger_rows": len(ledger), "budget_rows": len(budget), "recv_rows": len(recv),
            "recv_outstanding": sum(float(r["amount"]) - float(r["received"]) for r in recv)}


def recalc_workbook():
    """LibreOffice headless recalc; returns data_only workbook."""
    if RECALC_DIR.exists():
        shutil.rmtree(RECALC_DIR)
    src = RECALC_DIR / "in"
    out = RECALC_DIR / "out"
    src.mkdir(parents=True)
    shutil.copy(XLSX, src / "variance-pulse.xlsx")
    res = subprocess.run(
        ["soffice", "--headless", "--calc", "--convert-to", "xlsx",
         "--outdir", str(out), str(src / "variance-pulse.xlsx")],
        capture_output=True, text=True, timeout=180)
    assert res.returncode == 0, f"soffice failed: {res.stderr[-2000:]}"
    return openpyxl.load_workbook(out / "variance-pulse.xlsx", data_only=True)


class TestVariancePulse(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        import generate
        generate.main()
        cls.gt = ground_truth()
        cls.wb = recalc_workbook()

    def test_outputs_exist(self):
        self.assertTrue(XLSX.exists())
        for name in ("transactions.csv", "budget.csv", "receivables.csv"):
            self.assertTrue((DATA / name).exists())

    def test_deterministic_csvs(self):
        before = {p.name: hashlib.sha256(p.read_bytes()).hexdigest()
                  for p in DATA.glob("*.csv")}
        import generate
        generate.main()
        after = {p.name: hashlib.sha256(p.read_bytes()).hexdigest()
                 for p in DATA.glob("*.csv")}
        self.assertEqual(before, after)

    def test_sheet_names(self):
        self.assertEqual(self.wb.sheetnames,
                         ["Raw_Ledger", "Budget", "Summary", "Variance",
                          "Ageing", "Checks", "Dashboard"])

    def test_ledger_row_count(self):
        ws = self.wb["Raw_Ledger"]
        self.assertEqual(ws.max_row - 1, self.gt["ledger_rows"])
        self.assertGreater(self.gt["ledger_rows"], 200)

    def test_no_invalid_range_literals(self):
        src = openpyxl.load_workbook(XLSX)  # formulas, not values
        bad = []
        for ws in src.worksheets:
            for row in ws.iter_rows():
                for cell in row:
                    if isinstance(cell.value, str) and cell.value.startswith("="):
                        if re.search(r":\$?\d", cell.value):
                            bad.append((ws.title, cell.coordinate, cell.value))
        self.assertEqual(bad, [], f"invalid range literals: {bad}")

    def test_summary_matches_ground_truth(self):
        ws = self.wb["Summary"]
        for i, m in enumerate(sorted(self.gt["monthly"])):
            r = i + 2
            exp = self.gt["monthly"][m]
            self.assertEqual(ws.cell(row=r, column=1).value, m)
            for col, key in ((2, "income"), (3, "expense"), (4, "net"),
                             (5, "b_income"), (6, "b_expense"), (7, "b_net"),
                             (8, "variance")):
                self.assertAlmostEqual(ws.cell(row=r, column=col).value, exp[key], places=2,
                                       msg=f"Summary {m} col {col}")
        tr = len(self.gt["monthly"]) + 2
        total_net = sum(v["net"] for v in self.gt["monthly"].values())
        self.assertAlmostEqual(ws.cell(row=tr, column=4).value, total_net, places=2)
        self.assertEqual(ws.cell(row=tr, column=1).value, "TOTAL")

    def test_variance_matches_ground_truth(self):
        ws = self.wb["Variance"]
        for i, cat in enumerate(["Sales", "Purchases", "Rent", "Salaries",
                                 "Utilities", "Transport", "Misc"]):
            r = i + 2
            self.assertEqual(ws.cell(row=r, column=1).value, cat)
            self.assertAlmostEqual(ws.cell(row=r, column=2).value, self.gt["bcats"][cat], places=2)
            self.assertAlmostEqual(ws.cell(row=r, column=3).value, self.gt["cats"][cat], places=2)
            self.assertAlmostEqual(ws.cell(row=r, column=4).value,
                                   self.gt["cats"][cat] - self.gt["bcats"][cat], places=2)

    def test_ageing_buckets_match_ground_truth(self):
        ws = self.wb["Ageing"]
        for i, b in enumerate(["Current", "1-30", "31-60", "61-90", "90+", "Settled"]):
            r = i + 3
            self.assertEqual(ws.cell(row=r, column=10).value, b)
            self.assertAlmostEqual(ws.cell(row=r, column=11).value,
                                   self.gt["buckets"][b], places=2, msg=f"bucket {b}")
        self.assertAlmostEqual(ws.cell(row=9, column=11).value,
                               self.gt["recv_outstanding"], places=2)

    def test_all_checks_ok(self):
        ws = self.wb["Checks"]
        for r in range(2, 8):
            self.assertEqual(ws.cell(row=r, column=5).value, "OK",
                             msg=f"check failed: {ws.cell(row=r, column=1).value} "
                                 f"diff={ws.cell(row=r, column=4).value}")

    def test_dashboard_kpis_match(self):
        ws = self.wb["Dashboard"]
        total_inc = sum(v["income"] for v in self.gt["monthly"].values())
        total_exp = sum(v["expense"] for v in self.gt["monthly"].values())
        total_var = sum(v["variance"] for v in self.gt["monthly"].values())
        self.assertAlmostEqual(ws.cell(row=3, column=2).value, total_inc, places=2)
        self.assertAlmostEqual(ws.cell(row=4, column=2).value, total_exp, places=2)
        self.assertAlmostEqual(ws.cell(row=5, column=2).value, total_inc - total_exp, places=2)
        self.assertAlmostEqual(ws.cell(row=6, column=2).value, total_var, places=2)
        self.assertAlmostEqual(ws.cell(row=7, column=2).value, self.gt["buckets"]["90+"], places=2)

    def test_no_formula_errors(self):
        errors = []
        for ws in self.wb.worksheets:
            for row in ws.iter_rows():
                for cell in row:
                    if isinstance(cell.value, str) and cell.value.startswith("#"):
                        errors.append((ws.title, cell.coordinate, cell.value))
        self.assertEqual(errors, [], f"formula errors: {errors}")

    def test_dashboard_has_three_charts(self):
        src = openpyxl.load_workbook(XLSX)
        self.assertEqual(len(src["Dashboard"]._charts), 3)


if __name__ == "__main__":
    unittest.main()
