"""Tests of the builders against the real input workbooks (when they are in `in/`): the structure of what is built,
without LibreOffice. The whole pipeline with LibreOffice is `test_pipeline` (set TEP_SLOW=1: it takes a few minutes)."""
import os
import subprocess
import sys
import tempfile
import unittest
from decimal import Decimal as D
from pathlib import Path

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "scripts"))
from tep_calc import build_calc as bc  # noqa: E402
from tep_calc import build_form as bf  # noqa: E402
from tep_calc import model as m  # noqa: E402
from tep_calc import verify  # noqa: E402
from tep_calc.rules import Rules  # noqa: E402

CALC, FORM = ROOT / "in" / "calc" / "calc.xlsx", ROOT / "in" / "form" / "form.xlsx"
RULES = Rules.parse("milk=10", "meat=1.025", "1.03")  # the rules of the prices and the costs, to see them reach the sheets


@unittest.skipUnless(CALC.exists() and FORM.exists(), "the input workbooks are not in in/")
class BuildTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tmp = tempfile.TemporaryDirectory()
        work = Path(cls.tmp.name)
        wb = load_workbook(CALC)
        cls.base = m.read_inputs(wb, 2027)
        wf, wv = load_workbook(FORM), load_workbook(FORM, data_only=True)
        cls.plan = m.read_plan(wf[m.FORM_SHEET], wv[m.FORM_SHEET], cls.base)
        base_totals = m.compute(cls.base)
        cls.economies = RULES.economies(cls.base, base_totals, bf.YEARS)
        bc.build(CALC, FORM, work / "calc.xlsx", cls.economies, RULES.notes(cls.economies))
        cls.totals = m.all_totals(cls.base, cls.plan, cls.economies)
        cls.figures = {year: m.form_figures(t) for year, t in cls.totals.items()}
        bf.build(FORM, work / "form.xlsx", cls.figures, None, fix_2027=True)
        cls.calc, cls.form, cls.original = load_workbook(work / "calc.xlsx"), load_workbook(work / "form.xlsx"), load_workbook(FORM)

    @classmethod
    def tearDownClass(cls):
        cls.tmp.cleanup()

    def test_the_summary_opens_first_and_the_years_follow_2027(self):
        self.assertEqual(self.calc.sheetnames[:4], [bc.SUMMARY, *m.titles(2027).values()])
        self.assertEqual(self.calc.sheetnames[4:], [t for year in (2028, 2029, 2030) for t in m.titles(year).values()])
        self.assertTrue(self.calc[bc.SUMMARY].sheet_view.tabSelected)
        self.assertFalse(any(self.calc[t].sheet_view.tabSelected for t in self.calc.sheetnames[1:]))

    def test_the_sheets_of_the_forecast_years_point_at_their_own_year(self):
        for year in (2028, 2029, 2030):
            for title in m.titles(year).values():
                formulas = [c.value for row in self.calc[title].iter_rows() for c in row if isinstance(c.value, str) and c.value.startswith("=")]
                self.assertTrue(formulas)
                self.assertFalse(any("2027" in f for f in formulas), title)
                self.assertTrue(all(str(year) in f for f in formulas if "!" in f), title)
                self.assertEqual(self.calc[title]["C3"].value, f"{year} год")

    def test_the_typed_inputs_are_the_plan(self):
        for year in (2028, 2029, 2030):
            self.assertEqual(m.read_inputs(self.calc, year), m.plan_year(self.base, self.totals[2027], self.plan.targets[year], self.economies[year]))
            self.assertEqual(self.calc[m.titles(year)["rev"]]["B5"].value, bc.MILK_SOURCE_LABEL)
        self.assertIsNone(self.calc["СЕБЕСТОИМОСТЬ 2028"]["Y21"].value)  # the stray number of 2027 is not copied along
        milk = [self.calc[m.titles(y)["rev"]]["C7"].value for y in (2027, 2028, 2029, 2030)]
        self.assertEqual(milk, [self.base.products["milk"].price[0] + 10 * n for n in range(4)])  # +10 rubles a tonne a year reach the blue cells

    def test_the_ratios_of_the_new_sheets_are_guarded(self):
        for year in (2028, 2029, 2030):
            for kind, rows in bc.RATIO_ROWS.items():
                for row in rows:
                    for col in m.PERIOD_COLS + ("C", "X"):
                        formula = self.calc[m.titles(year)[kind]][f"{col}{row}"].value
                        if isinstance(formula, str) and formula.startswith("="):
                            self.assertTrue(formula.startswith("=IF("), f"{year} {kind} {col}{row}: {formula}")

    def test_the_sheets_of_2027_are_not_touched(self):
        for title in m.titles(2027).values():
            self.assertEqual(verify._differ(load_workbook(CALC)[title], self.calc[title]), [])

    def test_the_summary_links_every_year_to_its_own_sheets(self):
        ws = self.calc[bc.SUMMARY]
        for r in range(6, ws.max_row + 1):
            for year, col in bc.SUMMARY_COLS.items():
                formula = ws[f"{col}{r}"].value
                if isinstance(formula, str) and formula.startswith("="):
                    self.assertNotIn(str(2027 if year != 2027 else 2028), formula)
                    self.assertIn(str(year), formula)

    def test_the_form_differs_from_the_original_only_where_planned(self):
        old, new = load_workbook(FORM)[m.FORM_SHEET], self.form[m.FORM_SHEET]
        expected = {f"{m.FORM_YEAR_COLS[y]}{r}" for y in bf.YEARS for r in (*bf.TYPED.values(), *bf.DERIVED)} | {"F51"}
        self.assertEqual(set(bf.changed_cells(old, new, max(old.max_row, new.max_row), max(old.max_column, new.max_column))), expected)
        self.assertEqual(verify._sheet_shape(old), verify._sheet_shape(new))

    def test_the_form_gets_whole_thousands_and_the_formulas_of_its_earlier_columns(self):
        ws = self.form[m.FORM_SHEET]
        for year in bf.YEARS:
            col = m.FORM_YEAR_COLS[year]
            for key, row in bf.TYPED.items():
                self.assertEqual(D(str(ws[f"{col}{row}"].value)), self.figures[year][key])
                self.assertEqual(ws[f"{col}{row}"].number_format, ws[f"F{row}"].number_format)
            self.assertEqual(ws[f"{col}49"].value, f"={col}47-{col}48")  # as D49
            self.assertEqual(ws[f"{col}57"].value, f"={col}46/{col}55")  # as F57
        self.assertEqual(ws["F51"].value, int(self.figures[2027]["livestock"]))  # the livestock profit of the calculator

    def test_a_wrong_rule_is_refused(self):
        with self.assertRaises(ValueError):
            m.grow_economies(self.base, self.totals[2027], (2028,), cost_ratio=D("-1"))


@unittest.skipUnless(os.environ.get("TEP_SLOW") and CALC.exists() and FORM.exists(), "set TEP_SLOW=1: LibreOffice, a few minutes")
class PipelineTest(unittest.TestCase):
    RULES = ["--price-step", "milk=10", "--price-ratio", "meat=1.025,rape=1.015,grain=1.015", "--cost-ratio", "1.01"]

    def test_the_whole_build_passes_its_checks(self):
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / "out"
            res = subprocess.run([sys.executable, "-I", str(ROOT / "scripts" / "build.py"), str(CALC), str(FORM), str(Path(tmp) / "work"), str(out), *self.RULES],
                                 capture_output=True, text=True, encoding="utf-8")
            self.assertEqual(res.returncode, 0, res.stdout[-3000:] + res.stderr[-3000:])
            self.assertIn("all checks passed", res.stdout)
            self.assertEqual(sorted(p.name for p in out.iterdir()), sorted([CALC_NAME, FORM_NAME]))


CALC_NAME = "КАЛЬКУЛЯТОР ВЫРУЧКИ по филиалу БУБНЫ 2027-2030.xlsx"
FORM_NAME = "форма сх 2026-2030 (заполненная) с расчётом 2028-2030.xlsx"

if __name__ == "__main__":
    unittest.main()
