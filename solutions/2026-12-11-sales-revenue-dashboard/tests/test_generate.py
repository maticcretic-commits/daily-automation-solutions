#!/usr/bin/env python3
"""Tests for RevenuePulse (run from the build directory).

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
XLSX = os.path.join(BASE, "sales-revenue-dashboard.xlsx")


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
    tmp = tempfile.mkdtemp(prefix="revenuepulse-recalc-")
    srcdir = os.path.join(tmp, "src")
    outdir = os.path.join(tmp, "out")
    os.makedirs(srcdir)
    os.makedirs(outdir)
    shutil.copy(XLSX, os.path.join(srcdir, "sales-revenue-dashboard.xlsx"))
    p = subprocess.run(
        ["soffice", "--headless", "--calc", "--convert-to", "xlsx",
         "--outdir", outdir,
         os.path.join(srcdir, "sales-revenue-dashboard.xlsx")],
        capture_output=True, text=True, timeout=300)
    if p.returncode != 0:
        raise RuntimeError(f"soffice failed: {p.stderr[-2000:]}")
    converted = os.path.join(outdir, "sales-revenue-dashboard.xlsx")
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
        self.assertEqual(self.gt["rows"], 933)

    def test_totals_positive(self):
        self.assertGreater(self.gt["total_net"], 0)
        self.assertGreater(self.gt["total_gross"], self.gt["total_net"])

    def test_discount_rate_in_band(self):
        self.assertGreater(self.gt["discount_rate"], 0)
        self.assertLess(self.gt["discount_rate"], 0.25)

    def test_july_is_the_spike(self):
        self.assertEqual(self.gt["spike_months"], ["2026-07"])
        self.assertEqual(self.gt["best_month"], "2026-07")

    def test_september_beats_april_on_orders(self):
        self.assertGreater(self.gt["monthly"]["2026-09"]["orders"],
                           self.gt["monthly"]["2026-04"]["orders"])

    def test_top3_share_over_40pct(self):
        self.assertGreater(self.gt["top3_share"], 0.40)

    def test_top_customer_is_courts(self):
        self.assertEqual(self.gt["top_customer"], "Courts Megastore")

    def test_top10_sums_below_total(self):
        top10_net = sum(t["net"] for t in self.gt["top10"])
        self.assertGreater(top10_net, 0)
        self.assertLess(top10_net, self.gt["total_net"])

    def test_attainment_mix(self):
        atts = [v["attainment"] for v in self.gt["monthly"].values()]
        self.assertTrue(any(a < 1.0 for a in atts))
        self.assertTrue(any(a > 1.0 for a in atts))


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
        # ($H$2:$H$2000, never $H$2:$2000).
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

    def test_daily_uses_date_criteria(self):
        ws = self.wb["Daily_Trend"]
        self.assertIn("SUMIFS(Raw_Sales!", ws["D2"].value)
        self.assertIn("Raw_Sales!$A$2", ws["D2"].value)

    def test_raw_derived_columns_are_formulas(self):
        ws = self.wb["Raw_Sales"]
        self.assertTrue(ws["J2"].value.startswith("=G2*H2"))
        self.assertTrue(ws["L2"].value.startswith("=J2-K2"))
        self.assertIn("TEXT(A2", ws["M2"].value)
        self.assertIn("WEEKDAY(A2", ws["N2"].value)

    def test_spike_flag_formula(self):
        ws = self.wb["Monthly_Trend"]
        self.assertIn("STDEVP", ws["J2"].value)
        self.assertIn("AVERAGE($F$2:$F$7)", ws["J2"].value)

    def test_target_links_to_targets_sheet(self):
        ws = self.wb["Monthly_Trend"]
        self.assertEqual(ws["G2"].value, "=Targets!B2")

    def test_dashboard_focus_selectors_are_sumifs(self):
        ws = self.wb["Dashboard"]
        self.assertIn("SUMIFS(Raw_Sales!", ws["B7"].value)
        self.assertIn("$B$2", ws["B7"].value)
        self.assertIn("SUMIFS(Raw_Sales!", ws["B8"].value)
        self.assertIn("$B$3", ws["B8"].value)

    def test_top10_uses_unique_rank(self):
        ws = self.wb["Product"]
        n_products = len(load_gt()["products"])
        # plast = n+1; prod_total = n+2; top_hdr = n+4; hdr_row = n+5
        hdr_row = n_products + 5
        first = hdr_row + 1
        self.assertIn("RANK(", ws["J2"].value)
        self.assertIn("COUNTIF(", ws["J2"].value)
        self.assertIn("INDEX(", ws.cell(row=first, column=2).value)
        self.assertIn("MATCH(", ws.cell(row=first, column=2).value)

    def test_three_charts_present(self):
        self.assertEqual(len(self.wb["Dashboard"]._charts), 3)

    def test_eleven_sheets(self):
        self.assertEqual(len(self.wb.sheetnames), 11)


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

    def test_daily_rows(self):
        v = self.values["Daily_Trend"]
        days = sorted(self.gt["daily"])
        for spot in (0, 50, 100, len(days) - 1):
            i = spot + 2
            exp = self.gt["daily"][days[spot]]
            self.assertEqual(v[(i, 2)], exp["orders"])
            self.assertAlmostEqual(v[(i, 4)], exp["net"], places=2)
        total_net = sum(v[(i, 4)] for i in range(2, len(days) + 2))
        self.assertAlmostEqual(total_net, self.gt["total_net"], places=2)

    def test_weekly_rows(self):
        v = self.values["Weekly_Trend"]
        for i, wdate in enumerate(self.gt["week_starts"], start=2):
            exp = self.gt["weekly"][wdate]
            self.assertEqual(v[(i, 2)], exp["orders"])
            self.assertAlmostEqual(v[(i, 4)], exp["net"], places=2)

    def test_monthly_rows(self):
        v = self.values["Monthly_Trend"]
        for i, m in enumerate(self.gt["months"], start=2):
            exp = self.gt["monthly"][m]
            self.assertEqual(v[(i, 1)], m)
            self.assertEqual(v[(i, 2)], exp["orders"])
            self.assertAlmostEqual(v[(i, 6)], exp["net"], places=2)
            self.assertAlmostEqual(v[(i, 7)], exp["target"], places=2)
            self.assertAlmostEqual(v[(i, 8)], exp["attainment"], places=4)

    def test_july_spike_flagged(self):
        v = self.values["Monthly_Trend"]
        flags = {v[(i, 1)]: v.get((i, 10), "") for i in range(2, 8)}
        self.assertEqual(flags["2026-07"], "SPIKE")
        self.assertEqual(sum(1 for f in flags.values() if f == "SPIKE"), 1)

    def test_targets_rows(self):
        v = self.values["Targets"]
        for i, m in enumerate(self.gt["months"], start=2):
            self.assertEqual(v[(i, 1)], m)
            self.assertAlmostEqual(v[(i, 2)], self.gt["targets"][m],
                                   places=2)
            self.assertAlmostEqual(v[(i, 3)], self.gt["monthly"][m]["net"],
                                   places=2)

    def test_product_rows(self):
        v = self.values["Product"]
        n_products = len(self.gt["products"])
        for i, p in enumerate(sorted(self.gt["products"]), start=2):
            exp = self.gt["products"][p]
            self.assertEqual(v[(i, 1)], p)
            self.assertEqual(v[(i, 3)], exp["orders"])
            self.assertAlmostEqual(v[(i, 7)], exp["net"], places=2)
        total_net = sum(v[(i, 7)] for i in range(2, n_products + 2))
        self.assertAlmostEqual(total_net, self.gt["total_net"], places=2)

    def test_top10_rows(self):
        v = self.values["Product"]
        hdr_row = len(self.gt["products"]) + 5
        for k, exp in enumerate(self.gt["top10"], start=1):
            r = hdr_row + k
            self.assertEqual(v[(r, 1)], k)
            self.assertEqual(v[(r, 2)], exp["product"])
            self.assertEqual(v[(r, 3)], exp["category"])
            self.assertEqual(v[(r, 4)], exp["orders"])
            self.assertAlmostEqual(v[(r, 5)], exp["net"], places=2)

    def test_customer_rows_sorted_by_net_desc(self):
        v = self.values["Customer"]
        nets = [v[(i, 3)] for i in range(2, 14)]
        self.assertEqual(nets, sorted(nets, reverse=True))
        for i, c in enumerate(self.gt["customers_sorted"], start=2):
            exp = self.gt["customers"][c]
            self.assertEqual(v[(i, 1)], c)
            self.assertEqual(v[(i, 2)], exp["orders"])
            self.assertAlmostEqual(v[(i, 3)], exp["net"], places=2)
        self.assertAlmostEqual(v[(14, 5)], 1.0, places=4)
        top3 = sum(v[(i, 3)] for i in range(2, 5))
        self.assertAlmostEqual(top3 / self.gt["total_net"],
                               self.gt["top3_share"], places=4)

    def test_region_rows(self):
        v = self.values["Region"]
        for i, reg in enumerate(sorted(self.gt["region"]), start=2):
            exp = self.gt["region"][reg]
            self.assertEqual(v[(i, 1)], reg)
            self.assertEqual(v[(i, 2)], exp["orders"])
            self.assertAlmostEqual(v[(i, 3)], exp["net"], places=2)

    def test_dashboard_kpis(self):
        v = self.values["Dashboard"]
        self.assertAlmostEqual(v[(5, 2)], self.gt["total_net"], places=2)
        self.assertEqual(v[(6, 2)], self.gt["total_orders"])
        self.assertAlmostEqual(v[(7, 2)], self.gt["focus_month_net"],
                               places=2)
        self.assertAlmostEqual(v[(8, 2)], self.gt["focus_region_net"],
                               places=2)
        self.assertEqual(v[(9, 2)], self.gt["top_customer"])
        self.assertEqual(v[(10, 2)], self.gt["best_month"])
        self.assertAlmostEqual(v[(11, 2)], self.gt["discount_rate"],
                               places=4)

    def test_dashboard_monthly_table(self):
        v = self.values["Dashboard"]
        for i, m in enumerate(self.gt["months"], start=14):
            exp = self.gt["monthly"][m]
            self.assertEqual(v[(i, 1)], m)
            self.assertAlmostEqual(v[(i, 2)], exp["net"], places=2)
            self.assertAlmostEqual(v[(i, 3)], exp["target"], places=2)
            self.assertAlmostEqual(v[(i, 4)], exp["attainment"], places=4)

    def test_all_checks_pass(self):
        v = self.values["Checks"]
        for i in range(2, 19):
            self.assertEqual(v[(i, 4)], "PASS",
                             f"check row {i} ({v[(i, 1)]}) failed")


if __name__ == "__main__":
    unittest.main()
