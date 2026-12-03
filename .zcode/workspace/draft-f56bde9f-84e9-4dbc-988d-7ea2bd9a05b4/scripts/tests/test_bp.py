"""Tests of the business-plan builder: pure helpers and an end-to-end build of the workbook.

run: python -I -m unittest discover -s scripts/tests -t .
"""
import json
import subprocess
import sys
import unittest
from pathlib import Path

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "scripts"))

from bp import sources  # noqa: E402
from bp import summary  # noqa: E402

SRC = ROOT / "inputs" / "bp2027.xlsx"
CALC = ROOT / "inputs" / "calc.xlsx"
TMP = ROOT / "work" / "test"
PY = sys.executable
YELLOW = "FFFFFFCC"


class PureHelpers(unittest.TestCase):
    def test_calibrated_wages_hit_quarterly_targets(self):
        wages = sources.calibrate_wages()
        self.assertEqual(len(wages), 12)
        fund = 0.0
        hc = 0.0
        targets = iter(sources.WAGE_TARGET_CUM)
        for i, w in enumerate(wages):
            fund += sources.HC_2027[i] * w / 1000
            hc += sources.HC_2027[i]
            if i % 3 == 2:
                self.assertAlmostEqual(fund / hc * 1000, next(targets), delta=0.5)

    def test_monthly_investments_sum_to_the_control_total(self):
        self.assertAlmostEqual(sum(sources.INVEST_MONTH), 12412.0, delta=0.001)

    def test_headcount_quarterly_averages(self):
        for qi, expected in enumerate(sources.HC_Q_CUM):
            months = sources.HC_2027[: 3 * (qi + 1)]
            self.assertAlmostEqual(sum(months) / len(months), expected, delta=0.06)

    def test_summary_layout_columns(self):
        self.assertEqual(len(summary.TM), 12)
        self.assertEqual([None] + summary.TC[1:], summary.TC)
        # cumulative columns: I = Jan..Feb, K = Q1, M = Jan..Apr, ..., W = 9 months, ..., AC = year
        self.assertEqual(summary.TQ, [summary.TC[2], summary.TC[5], summary.TC[8], summary.TC[11]])
        self.assertEqual(summary.ROWS_68[43], 6)  # revenue row of 6.8 reads row 6 of ПРИБЫЛЬ 54


@unittest.skipUnless(SRC.exists() and CALC.exists(), "source files are not available")
class EndToEnd(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        TMP.mkdir(parents=True, exist_ok=True)
        cls.build = TMP / "build.xlsx"
        subprocess.run([PY, "-I", str(ROOT / "scripts" / "bp_build.py"), str(SRC), str(CALC), str(cls.build)], check=True,
                       capture_output=True)
        cls.registry = json.loads(cls.build.with_suffix(".registry.json").read_text(encoding="utf-8"))

    def test_registry_references_every_key_used_by_the_forms(self):
        asm = self.registry["asm"]
        for key in ("rev_total", "vp_cur_m", "output_m", "va_m", "mat_m", "invest_m", "hc", "wage", "subsidy", "help_total"):
            self.assertIn(key, asm)
        facts = self.registry["facts"]
        for key in ("rev", "cost", "profit", "net", "wage", "hc", "rev_emp", "va_emp", "va", "output", "pay_list", "taxes"):
            self.assertIn(key, facts["row"])

    def test_yellow_sheets_are_not_edited(self):
        """Every cell of a yellow (approved) sheet keeps its content and formula."""
        orig, built = load_workbook(SRC), load_workbook(self.build)
        changed = []
        for ws in orig.worksheets:
            if ws.sheet_properties.tabColor is None or str(ws.sheet_properties.tabColor.rgb) != YELLOW:
                continue
            other = built[ws.title]
            for row in ws.iter_rows():
                for c in row:
                    if c.value != other[c.coordinate].value:
                        changed.append(f"{ws.title}!{c.coordinate}")
        self.assertEqual(changed, [])

    def test_summary_forms_have_no_external_or_error_formulas(self):
        import re
        wb = load_workbook(self.build)
        for name in (summary.S68, summary.T13, summary.VP):
            for row in wb[name].iter_rows():
                for c in row:
                    if isinstance(c.value, str) and c.value.startswith("="):
                        self.assertIsNone(re.search(r"\[\d+\]", c.value), f"{name}!{c.coordinate}")
                        self.assertNotIn("#REF!", c.value, f"{name}!{c.coordinate}")
        ws = wb[summary.T13]
        self.assertIn("$AC$121", ws.print_area)
        self.assertEqual(ws["AB6"].value, "дек")
        self.assertEqual(ws["AC6"].value, "январь-декабрь")

    def test_control_figures_after_recalculation(self):
        recalc = TMP / "build_recalc.xlsx"
        launcher = Path.home() / ".zcode" / "cli" / "plugins" / "cache" / "zcode-plugins-official" / "spreadsheets"
        if not launcher.exists():
            self.skipTest("LibreOffice launcher is not installed")
        subprocess.run([PY, "-I", str(ROOT / "scripts" / "recalc.py"), str(self.build), str(recalc)], check=True,
                       capture_output=True)
        report = TMP / "verify_report.txt"
        res = subprocess.run([PY, "-I", str(ROOT / "scripts" / "bp" / "verify.py"), str(recalc),
                              str(self.build.with_suffix(".registry.json")), str(report)], capture_output=True)
        self.assertEqual(res.returncode, 0, report.read_text(encoding="utf-8")[-3000:])


if __name__ == "__main__":
    unittest.main()
