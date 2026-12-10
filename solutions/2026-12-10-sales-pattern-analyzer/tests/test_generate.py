#!/usr/bin/env python3
"""Tests for SalesPatternForge (run from the build directory).

Covers: data sanity, workbook formula hygiene (no short range literals,
no structured references), and a LibreOffice headless recalc of the
generated workbook against the independent Python ground truth in
data/ground_truth.json.

Run:  python3 -m unittest discover -s tests -v
"""
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA = os.path.join(BASE, "data")
XLSX = os.path.join(BASE, "sales-pattern-analyzer.xlsx")


def load_gt():
    with open(os.path.join(DATA, "ground_truth.json")) as f:
        return json.load(f)


def recalc_workbook():
    """LibreOffice headless recalc; returns {sheet: {(row, col): value}}.

    LO will NOT overwrite the source in place, so copy the xlsx into a
    src/ subdir and convert into a separate outdir, then read the
    converted file with data_only=True.
    """
    from openpyxl import load_workbook
    tmp = tempfile.mkdtemp(prefix="salespattern-recalc-")
    srcdir = os.path.join(tmp, "src")
    outdir = os.path.join(tmp, "out")
    os.makedirs(srcdir)
    os.makedirs(outdir)
    shutil.copy(XLSX, os.path.join(srcdir, "sales-pattern-analyzer.xlsx"))
    p = subprocess.run(
        ["soffice", "--headless", "--calc", "--convert-to", "xlsx",
         "--outdir", outdir,
         os.path.join(srcdir, "sales-pattern-analyzer.xlsx")],
        capture_output=True, text=True, timeout=300)
    if p.returncode != 0:
        raise RuntimeError(f"soffice failed: {p.stderr[-2000:]}")
    converted = os.path.join(outdir, "sales-pattern-analyzer.xlsx")
    wb = load_workbook(converted, data_only=True)
    values = {}
    for ws in wb.worksheets:
        cells = {}
        for row in ws.iter_rows():
            for c in row:
                if c.value is not None:
                    cells[(c.row, c.column)] = c.value
        values[ws.title] = cells
    shutil.rmtree(tmp, ignore_errors=True)
    return values


class TestDataSanity(unittest.TestCase):
    def setUp(self):
        self.gt = load_gt()

    def test_row_count(self):
        self.assertEqual(self.gt["rows"], 879)

    def test_totals_positive(self):
        self.assertGreater(self.gt["total_net"], 0)
        self.assertGreater(self.gt["total_gross"], self.gt["total_net"])

    def test_discount_rate_in_band(self):
        self.assertGreater(self.gt["discount_rate"], 0)
        self.assertLess(self.gt["discount_rate"], 0.25)

    def test_june_is_the_spike(self):
        self.assertEqual(self.gt["spike_months"], ["2026-06"])
        self.assertEqual(self.gt["best_month"], "2026-06")

    def test_weekend_beats_weekday(self):
        wd = self.gt["weekday"]
        weekend = (wd["Sat"]["orders"] + wd["Sun"]["orders"]) / 2
        weekday = sum(wd[d]["orders"] for d in
                      ["Mon", "Tue", "Wed", "Thu", "Fri"]) / 5
        self.assertGreater(weekend, weekday)

    def test_clearance_bucket_nonempty(self):
        self.assertGreater(self.gt["discount"][">10%"]["orders"], 0)

    def test_top10_sums_below_total(self):
        top10_net = sum(t["net"] for t in self.gt["top10"])
        self.assertGreater(top10_net, 0)
        self.assertLess(top10_net, self.gt["total_net"])


class TestFormulaHygiene(unittest.TestCase):
    def setUp(self):
        from openpyxl import load_workbook
        self.wb = load_workbook(XLSX)

    def _formulas(self):
        for ws in self.wb.worksheets:
            for row in ws.iter_rows():
                for c in row:
                    if isinstance(c.value, str) and c.value.startswith("="):
                        yield ws.title, c.coordinate, c.value

    def test_no_short_range_literals(self):
        # Every range literal must repeat the column letter on both ends
        # ($H$2:$H$5000, never $H$2:$5000).
        bad = [(s, co, f) for s, co, f in self._formulas()
               if re.search(r"\$[A-Z]+\$\d+:\$\d+", f)]
        self.assertEqual(bad, [], f"short range literals: {bad[:3]}")

    def test_no_structured_references(self):
        bad = [(s, co, f) for s, co, f in self._formulas()
               if "[" in f and "]" in f]
        self.assertEqual(bad, [], f"structured refs: {bad[:3]}")

    def test_monthly_uses_sumifs_on_raw(self):
        ws = self.wb["Monthly_Trend"]
        self.assertIn("SUMIFS(Raw_Sales!", ws["F2"].value)
        self.assertIn("COUNTIFS(Raw_Sales!", ws["B2"].value)

    def test_raw_derived_columns_are_formulas(self):
        ws = self.wb["Raw_Sales"]
        self.assertTrue(ws["J2"].value.startswith("=G2*H2"))
        self.assertTrue(ws["L2"].value.startswith("=J2-K2"))
        self.assertIn("TEXT(A2", ws["M2"].value)
        self.assertIn("WEEKDAY(A2", ws["N2"].value)

    def test_spike_flag_formula(self):
        ws = self.wb["Monthly_Trend"]
        self.assertIn("STDEVP", ws["I2"].value)
        self.assertIn("AVERAGE($F$2:$F$7)", ws["I2"].value)

    def test_top10_uses_unique_rank(self):
        ws = self.wb["Top_Products"]
        self.assertIn("RANK(", ws["E2"].value)
        self.assertIn("COUNTIF(", ws["E2"].value)
        self.assertIn("INDEX(", ws["B39"].value)
        self.assertIn("MATCH(", ws["B39"].value)

    def test_three_charts_present(self):
        self.assertEqual(len(self.wb["Dashboard"]._charts), 3)

    def test_ten_sheets(self):
        self.assertEqual(len(self.wb.sheetnames), 10)


class TestRecalc(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.gt = load_gt()
        cls.values = recalc_workbook()

    def test_no_formula_errors(self):
        errs = []
        for sheet, cells in self.values.items():
            for (r, c), v in cells.items():
                if isinstance(v, str) and v.startswith("#"):
                    errs.append((sheet, r, c, v))
        self.assertEqual(errs, [], f"formula errors: {errs[:5]}")

    def test_raw_sales_total_row(self):
        v = self.values["Raw_Sales"]
        total_row = self.gt["rows"] + 2
        self.assertAlmostEqual(v[(total_row, 12)], self.gt["total_net"],
                               places=2)
        self.assertAlmostEqual(v[(total_row, 10)], self.gt["total_gross"],
                               places=2)
        self.assertAlmostEqual(v[(total_row, 11)], self.gt["total_discount"],
                               places=2)

    def test_monthly_rows(self):
        v = self.values["Monthly_Trend"]
        for i, m in enumerate(self.gt["months"], start=2):
            exp = self.gt["monthly"][m]
            self.assertEqual(v[(i, 1)], m)
            self.assertEqual(v[(i, 2)], exp["orders"])
            self.assertAlmostEqual(v[(i, 6)], exp["net"], places=2)
            self.assertAlmostEqual(v[(i, 7)], exp["aov"], places=2)

    def test_june_spike_flagged(self):
        v = self.values["Monthly_Trend"]
        flags = {v[(i, 1)]: v.get((i, 9), "") for i in range(2, 8)}
        self.assertEqual(flags["2026-06"], "SPIKE")
        self.assertEqual(sum(1 for f in flags.values() if f == "SPIKE"), 1)

    def test_category_rows(self):
        v = self.values["Category"]
        for i, c in enumerate(sorted(self.gt["category"]), start=2):
            exp = self.gt["category"][c]
            self.assertEqual(v[(i, 1)], c)
            self.assertEqual(v[(i, 2)], exp["orders"])
            self.assertAlmostEqual(v[(i, 6)], exp["net"], places=2)
        total_net = sum(v[(i, 6)] for i in range(2, 7))
        self.assertAlmostEqual(total_net, self.gt["total_net"], places=2)

    def test_region_rows(self):
        v = self.values["Region"]
        for i, reg in enumerate(sorted(self.gt["region"]), start=2):
            exp = self.gt["region"][reg]
            self.assertEqual(v[(i, 1)], reg)
            self.assertEqual(v[(i, 2)], exp["orders"])
            self.assertAlmostEqual(v[(i, 3)], exp["net"], places=2)

    def test_weekday_rows(self):
        v = self.values["Weekday"]
        for i, wd in enumerate(["Mon", "Tue", "Wed", "Thu", "Fri", "Sat",
                                "Sun"], start=2):
            exp = self.gt["weekday"][wd]
            self.assertEqual(v[(i, 1)], wd)
            self.assertEqual(v[(i, 2)], exp["orders"])
            self.assertAlmostEqual(v[(i, 3)], exp["net"], places=2)

    def test_discount_rows(self):
        v = self.values["Discount"]
        for i, b in enumerate(["No discount", "1-5%", "6-10%", ">10%"],
                              start=2):
            exp = self.gt["discount"][b]
            self.assertEqual(v[(i, 1)], b)
            self.assertEqual(v[(i, 2)], exp["orders"])
            self.assertAlmostEqual(v[(i, 6)], exp["net"], places=2)

    def test_top10_rows(self):
        v = self.values["Top_Products"]
        for k, exp in enumerate(self.gt["top10"], start=1):
            r = 38 + k
            self.assertEqual(v[(r, 1)], k)
            self.assertEqual(v[(r, 2)], exp["product"])
            self.assertEqual(v[(r, 3)], exp["category"])
            self.assertEqual(v[(r, 4)], exp["orders"])
            self.assertAlmostEqual(v[(r, 5)], exp["net"], places=2)

    def test_dashboard_kpis(self):
        v = self.values["Dashboard"]
        self.assertAlmostEqual(v[(2, 2)], self.gt["total_net"], places=2)
        self.assertEqual(v[(3, 2)], self.gt["total_orders"])
        self.assertAlmostEqual(v[(4, 2)], self.gt["aov"], places=2)
        self.assertEqual(v[(5, 2)], self.gt["best_month"])
        self.assertEqual(v[(6, 2)], self.gt["top_category"])
        self.assertAlmostEqual(v[(7, 2)], self.gt["discount_rate"],
                               places=4)

    def test_all_checks_pass(self):
        v = self.values["Checks"]
        for i in range(2, 14):
            self.assertEqual(v[(i, 4)], "PASS",
                             f"check row {i} ({v[(i, 1)]}) failed")


if __name__ == "__main__":
    unittest.main()
