#!/usr/bin/env python3
"""Tests for FinanceMISForge (run from the build directory).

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
XLSX = os.path.join(BASE, "finance-mis-dashboard.xlsx")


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
    tmp = tempfile.mkdtemp(prefix="finmis-recalc-")
    srcdir = os.path.join(tmp, "src")
    outdir = os.path.join(tmp, "out")
    os.makedirs(srcdir)
    os.makedirs(outdir)
    shutil.copy(XLSX, os.path.join(srcdir, "finance-mis-dashboard.xlsx"))
    p = subprocess.run(
        ["soffice", "--headless", "--calc", "--convert-to", "xlsx",
         "--outdir", outdir,
         os.path.join(srcdir, "finance-mis-dashboard.xlsx")],
        capture_output=True, text=True, timeout=300)
    if p.returncode != 0:
        raise RuntimeError(f"soffice failed: {p.stderr[-2000:]}")
    converted = os.path.join(outdir, "finance-mis-dashboard.xlsx")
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

    def test_row_counts_positive(self):
        for k, v in self.gt["rows"].items():
            self.assertGreater(v, 100, msg=k)

    def test_totals_positive(self):
        t = self.gt["totals"]
        for k in ("sales", "cogs", "gross_profit", "expenses",
                  "collections", "net_profit", "outstanding"):
            self.assertGreater(t[k], 0, msg=k)

    def test_collection_efficiency_in_band(self):
        eff = self.gt["totals"]["collection_efficiency"]
        self.assertGreater(eff, 0.5)
        self.assertLess(eff, 1.0)

    def test_every_branch_profitable(self):
        for b in self.gt["branches"]:
            self.assertGreater(b["net_profit"], 0, msg=b["branch"])

    def test_ageing_buckets_sum_to_outstanding(self):
        total = sum(self.gt["ageing"]["outstanding"].values())
        self.assertAlmostEqual(total, self.gt["totals"]["outstanding"],
                               delta=1.0)

    def test_ageing_has_overdue_and_current(self):
        buckets = self.gt["ageing"]["outstanding"]
        self.assertGreater(buckets["90+"], 0)
        self.assertGreater(buckets["Current"], 0)

    def test_cashflow_cumulative_ends_at_net(self):
        cf = self.gt["cashflow"]
        self.assertAlmostEqual(
            cf[-1]["cumulative"],
            self.gt["totals"]["collections"] - self.gt["totals"]["expenses"],
            delta=1.0)

    def test_months_sum_to_totals(self):
        self.assertAlmostEqual(
            sum(m["sales"] for m in self.gt["months"]),
            self.gt["totals"]["sales"], delta=1.0)
        self.assertAlmostEqual(
            sum(m["net_profit"] for m in self.gt["months"]),
            self.gt["totals"]["net_profit"], delta=1.0)


class TestWorkbookFormulas(unittest.TestCase):
    def test_no_short_range_literals(self):
        # Excel range literals MUST repeat the column letter on both ends:
        # $H$2:$H$2000, never $H$2:$2000 (LibreOffice raises #NAME?).
        from openpyxl import load_workbook
        wb = load_workbook(XLSX)
        bad = []
        for ws in wb.worksheets:
            for row in ws.iter_rows():
                for c in row:
                    if isinstance(c.value, str) and c.value.startswith("="):
                        for m in re.finditer(r"\$[A-Z]+\$\d+:\$\d+", c.value):
                            bad.append(f"{ws.title}!{c.coordinate}: {m.group(0)}")
        self.assertEqual(bad, [])

    def test_no_structured_references(self):
        from openpyxl import load_workbook
        wb = load_workbook(XLSX)
        bad = []
        for ws in wb.worksheets:
            for row in ws.iter_rows():
                for c in row:
                    if isinstance(c.value, str) and ("[@" in c.value
                                                     or "tbl" in c.value.lower()):
                        bad.append(f"{ws.title}!{c.coordinate}")
        self.assertEqual(bad, [])

    def test_monthly_pnl_uses_sumifs_on_raw(self):
        from openpyxl import load_workbook
        wb = load_workbook(XLSX)
        ws = wb["Monthly_PnL"]
        self.assertTrue(str(ws["B4"].value).startswith("=SUMIFS(Raw_Sales!"))
        self.assertIn("Raw_Expenses!", str(ws["E4"].value))
        self.assertIn("Raw_Collections!", str(ws["F4"].value))

    def test_raw_sales_collected_uses_sumif(self):
        from openpyxl import load_workbook
        wb = load_workbook(XLSX)
        ws = wb["Raw_Sales"]
        self.assertIn("SUMIF(Raw_Collections!", str(ws["J2"].value))
        self.assertEqual(ws["K2"].value, "=F2-J2")

    def test_ageing_uses_editable_asof(self):
        from openpyxl import load_workbook
        wb = load_workbook(XLSX)
        self.assertEqual(wb["Ageing"]["B2"].value.date().isoformat(),
                         "2026-09-30")
        self.assertIn("Ageing!$B$2", str(wb["Raw_Sales"]["M2"].value))

    def test_dashboard_kpis_reference_focus_month(self):
        from openpyxl import load_workbook
        wb = load_workbook(XLSX)
        ws = wb["Dashboard"]
        self.assertEqual(ws["B3"].value, "2026-09")
        self.assertIn("$B$3", str(ws["B6"].value))
        self.assertIn("INDEX(Monthly_PnL!", str(ws["B6"].value))
        self.assertIn("Ageing!", str(ws["B10"].value))
        self.assertIn("Branch!", str(ws["B11"].value))

    def test_focus_month_has_dropdown(self):
        from openpyxl import load_workbook
        wb = load_workbook(XLSX)
        ws = wb["Dashboard"]
        dvs = list(ws.data_validations.dataValidation)
        self.assertEqual(len(dvs), 1)
        self.assertEqual(dvs[0].type, "list")
        self.assertIn("2026-09", dvs[0].formula1)

    def test_three_charts_present(self):
        from openpyxl import load_workbook
        wb = load_workbook(XLSX)
        self.assertEqual(len(wb["Dashboard"]._charts), 3)

    def test_ten_sheets(self):
        from openpyxl import load_workbook
        wb = load_workbook(XLSX)
        self.assertEqual(wb.sheetnames,
                         ["Guide", "Raw_Sales", "Raw_Expenses",
                          "Raw_Collections", "Monthly_PnL", "Branch",
                          "Ageing", "Cashflow", "Checks", "Dashboard"])


class TestLibreOfficeRecalc(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.gt = load_gt()
        cls.values = recalc_workbook()

    def test_no_formula_errors(self):
        errors = []
        for sheet, cells in self.values.items():
            for (r, c), v in cells.items():
                if isinstance(v, str) and v.startswith("#"):
                    errors.append(f"{sheet} R{r}C{c}: {v}")
        self.assertEqual(errors, [])

    def test_raw_sales_total_row(self):
        raw = self.values["Raw_Sales"]
        n = self.gt["rows"]["sales"]
        t = self.gt["totals"]
        self.assertAlmostEqual(raw[(n + 2, 6)], t["sales"], delta=1.0)
        self.assertAlmostEqual(raw[(n + 2, 7)], t["cogs"], delta=1.0)
        self.assertAlmostEqual(raw[(n + 2, 10)], t["collections"], delta=1.0)
        self.assertAlmostEqual(raw[(n + 2, 11)], t["outstanding"], delta=1.0)

    def test_raw_expenses_and_collections_totals(self):
        exp = self.values["Raw_Expenses"]
        coll = self.values["Raw_Collections"]
        self.assertAlmostEqual(
            exp[(self.gt["rows"]["expenses"] + 2, 4)],
            self.gt["totals"]["expenses"], delta=1.0)
        self.assertAlmostEqual(
            coll[(self.gt["rows"]["collections"] + 2, 5)],
            self.gt["totals"]["collections"], delta=1.0)

    def test_monthly_pnl_rows(self):
        pnl = self.values["Monthly_PnL"]
        for i, m in enumerate(self.gt["months"]):
            r = 4 + i
            self.assertAlmostEqual(pnl[(r, 2)], m["sales"], delta=1.0,
                                   msg=m["month"] + " sales")
            self.assertAlmostEqual(pnl[(r, 4)], m["gross_profit"], delta=1.0,
                                   msg=m["month"] + " gross")
            self.assertAlmostEqual(pnl[(r, 5)], m["expenses"], delta=1.0,
                                   msg=m["month"] + " expenses")
            self.assertAlmostEqual(pnl[(r, 6)], m["collections"], delta=1.0,
                                   msg=m["month"] + " collections")
            self.assertAlmostEqual(pnl[(r, 7)], m["net_profit"], delta=1.0,
                                   msg=m["month"] + " net")
        self.assertAlmostEqual(pnl[(10, 2)], self.gt["totals"]["sales"],
                               delta=1.0)
        self.assertAlmostEqual(pnl[(10, 7)], self.gt["totals"]["net_profit"],
                               delta=1.0)

    def test_branch_rows(self):
        br = self.values["Branch"]
        for i, b in enumerate(self.gt["branches"]):
            r = 4 + i
            self.assertAlmostEqual(br[(r, 2)], b["sales"], delta=1.0,
                                   msg=b["branch"] + " sales")
            self.assertAlmostEqual(br[(r, 6)], b["net_profit"], delta=1.0,
                                   msg=b["branch"] + " net")
            self.assertAlmostEqual(br[(r, 9)], b["collection_efficiency"],
                                   delta=0.001,
                                   msg=b["branch"] + " coll eff")
        self.assertAlmostEqual(br[(7, 2)], self.gt["totals"]["sales"],
                               delta=1.0)
        self.assertAlmostEqual(br[(7, 6)], self.gt["totals"]["net_profit"],
                               delta=1.0)

    def test_ageing_buckets(self):
        ag = self.values["Ageing"]
        buckets = ["Current", "1-30", "31-60", "61-90", "90+", "Settled"]
        for i, b in enumerate(buckets):
            r = 5 + i
            self.assertAlmostEqual(
                ag[(r, 2)], self.gt["ageing"]["outstanding"][b], delta=1.0,
                msg=b + " outstanding")
            self.assertEqual(ag[(r, 3)], self.gt["ageing"]["counts"][b],
                             msg=b + " count")
        self.assertAlmostEqual(ag[(11, 2)], self.gt["totals"]["outstanding"],
                               delta=1.0)

    def test_cashflow_rows(self):
        cf = self.values["Cashflow"]
        for i, m in enumerate(self.gt["cashflow"]):
            r = 4 + i
            self.assertAlmostEqual(cf[(r, 2)], m["cash_in"], delta=1.0,
                                   msg=m["month"] + " cash in")
            self.assertAlmostEqual(cf[(r, 3)], m["cash_out"], delta=1.0,
                                   msg=m["month"] + " cash out")
            self.assertAlmostEqual(cf[(r, 4)], m["net_cash"], delta=1.0,
                                   msg=m["month"] + " net cash")
            self.assertAlmostEqual(cf[(r, 5)], m["cumulative"], delta=1.0,
                                   msg=m["month"] + " cumulative")
        self.assertAlmostEqual(cf[(10, 4)],
                               self.gt["totals"]["collections"]
                               - self.gt["totals"]["expenses"], delta=1.0)

    def test_dashboard_kpis_focus_month(self):
        dash = self.values["Dashboard"]
        fm = self.gt["focus_month_kpis"]
        self.assertAlmostEqual(dash[(6, 2)], fm["sales"], delta=1.0)
        self.assertAlmostEqual(dash[(7, 2)], fm["gross_profit"], delta=1.0)
        self.assertAlmostEqual(dash[(8, 2)], fm["net_profit"], delta=1.0)
        self.assertAlmostEqual(dash[(9, 2)], fm["collection_efficiency"],
                               delta=0.001)
        self.assertAlmostEqual(dash[(10, 2)], self.gt["ageing"]["overdue_90plus"],
                               delta=1.0)
        self.assertEqual(dash[(11, 2)], self.gt["best_branch"])

    def test_all_checks_pass(self):
        checks = self.values["Checks"]
        for r in range(4, 14):
            self.assertEqual(checks[(r, 4)], "PASS", msg=f"Checks row {r}")


if __name__ == "__main__":
    unittest.main()
