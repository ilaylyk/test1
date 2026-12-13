"""Tests of scripts/revise_form.py: the branch form «ТЭП (2)» follows the revised headcount of 2027 by its own formulas.

run: python -I -m unittest discover -s scripts/tests -t .
"""
import sys
import unittest
from pathlib import Path

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "scripts"))

import revise_form  # noqa: E402
from bp import sources  # noqa: E402

FORM = ROOT / "inputs" / "forma4" / "forma_sh_2026-2030_filled.xlsx"


class ReviseForm(unittest.TestCase):
    def setUp(self):
        if not FORM.exists():
            self.skipTest("the filled form of the branch is not available")

    def test_one_cell_changes_and_the_form_counts_the_rest(self):
        wb = load_workbook(FORM)
        before = {(c.coordinate, c.value) for row in wb[revise_form.SHEET].iter_rows() for c in row}
        shown = revise_form.revise(wb)
        after = {(c.coordinate, c.value) for row in wb[revise_form.SHEET].iter_rows() for c in row}
        self.assertEqual(after - before, {(revise_form.HC_CELL, sources.HC_TOTAL_2027)})
        self.assertEqual([x for x in before if x not in after], [(revise_form.HC_CELL, sources.HC_FORM_2027)])
        self.assertEqual(shown["hc"], 165)
        self.assertAlmostEqual(shown["rev_emp_rate"], sources.rev_emp_rate(), delta=0.05)  # the form and the plan: 102,6 %
        self.assertGreaterEqual(shown["rev_emp_rate"], sources.REV_EMP_MIN * 100)
        self.assertEqual((round(shown["rev_emp"], 2), round(shown["va_emp"], 2)), (107.73, 28.97))

    def test_another_form_is_refused(self):
        wb = load_workbook(FORM)
        wb[revise_form.SHEET][revise_form.HC_CELL] = 150  # not the form of 08.12.2026 the revision was made against
        with self.assertRaises(SystemExit):
            revise_form.revise(wb)


if __name__ == "__main__":
    unittest.main()
