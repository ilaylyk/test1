"""Tests of the business-plan builder: pure helpers and an end-to-end build of the workbook.

run: python -I -m unittest discover -s scripts/tests -t .
"""
import json
import subprocess
import sys
import unittest
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "scripts"))

from bp import sources  # noqa: E402
from bp import summary  # noqa: E402
from bp.common import q, ref  # noqa: E402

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

    def test_relink_maps_old_workbooks_with_row_shifts(self):
        from bp import crops
        vsp = crops.EXT_REF.sub(crops._mapper(crops.T13C, 11), "=ROUND('[2]вспомог растен'!G11/1000,1)")
        self.assertEqual(vsp, f"=ROUND({q(crops.VSP)}!G10/1000,1)")  # the auxiliary sheet is one row shorter above row 18
        own = crops.EXT_REF.sub(crops._mapper(crops.T13C, 21), "=ROUND(415/('[2]табл 13'!$D$9/2)*'[2]табл 13'!D20,1)")
        self.assertEqual(own, f"=ROUND(415/({q(crops.T13C)}!$D$10/2)*{q(crops.T13C)}!D21,1)")  # old «табл 13» had a row more
        same = crops.EXT_REF.sub(crops._mapper(crops.T13C, 11), "=ROUND('[2]мин удобрения'!V9/1.2,2)")
        self.assertEqual(same, f"=ROUND({q(crops.UD)}!V9/1.2,2)")
        self.assertIsNone(crops.EXT_REF.search("='РАСТЕНИЕВОДСТВО 4'!N10+'РАСТЕНИЕВОДСТВО 4'!N13"))

    def test_balance_rows_reference_existing_tables(self):
        from bp import crops
        for row, d in crops.BAL_ROWS.items():
            self.assertIn(d.get("kind"), ("stock", "feed", "seeds", None))
            if d.get("price"):
                self.assertIn("cost", d)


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

    def test_crop_forms_are_relinked_and_close_with_the_core_forms(self):
        """No references to the workbooks of previous years; totals of 11 / 23 read 7.4 / 7.5; table 13 counts material costs once."""
        import re
        from bp import crops
        left = self.registry["external_left"]
        rebuilt = (crops.T11, crops.T23, crops.T13C, crops.NZP, crops.VSP, crops.BAL, crops.FEED, crops.RECIPE, crops.MTZ12, crops.MTZ24)
        self.assertFalse([x for x in left if x.split("!")[0] in rebuilt])
        wb = load_workbook(self.build)
        for name in rebuilt:
            self.assertEqual(wb[name].sheet_state, "visible", name)
            for row in wb[name].iter_rows():
                for c in row:
                    if isinstance(c.value, str) and c.value.startswith("="):
                        self.assertIsNone(re.search(r"\[\d+\]", c.value), f"{name}!{c.coordinate}")
                        self.assertNotIn("#REF!", c.value, f"{name}!{c.coordinate}")
        t11 = wb[crops.T11]
        self.assertEqual(t11["K8"].value, f"=I8*{ref(crops.REV75, '$T$8')}/1000")
        self.assertIn(crops.COST74, t11["N8"].value)  # cost of the quarter from 7.4
        t13 = wb[crops.T13C]
        self.assertIn("K11+P11+Q11+U11+AE11", t13["J11"].value)
        self.assertIn("R11+S11+T11+AA11+AD11", t13["K11"].value)
        self.assertIn(crops.VP, t13["AF11"].value)  # comparable prices come from the gross output sheet
        self.assertTrue(wb[crops.BAL]["F36"].value.startswith("=IF("))

    def test_livestock_forms_bind_the_unit_costs_to_the_core_forms(self):
        """Milk cost and cost of the live weight come from the calculator (7.4); МТЗ 24 reads the cost sheet 25."""
        from bp import livestock
        wb = load_workbook(self.build)
        for name in (livestock.C25, livestock.W26, livestock.MTZ24):
            self.assertEqual(wb[name].sheet_state, "visible", name)
        c25 = wb[livestock.C25]
        self.assertEqual(c25["W9"].value, f"={ref(livestock.COST74, 'I18')}")
        self.assertIn(ref(livestock.COST74, "H19"), c25["W12"].value)  # the gain cost is solved from the calculator
        self.assertIn(q(sources.ASM), c25["F28"].value)  # social contributions at the rate of the whole plan
        self.assertIn(ref(livestock.FEED, "E15"), c25["G28"].value)
        w26 = wb[livestock.W26]
        self.assertEqual(w26["C11"].value, "=SUM(C12:C15)")
        self.assertEqual(w26["C18"].value, "=C16-C17")  # the opening stock is counted once
        self.assertIn(ref(livestock.C25, "W11"), w26["E12"].value)
        self.assertIn(ref(livestock.C25, "W12"), w26["E13"].value)
        mtz = wb[livestock.MTZ24]
        self.assertEqual(mtz["J24"].value, "=J21+J23")
        self.assertIn(livestock.C25, mtz["J8"].value)

    def test_cash_budget_and_cost_forms_bind_to_the_core_forms(self):
        """The cash budget reads 7.5, ПРИБЫЛЬ 54 and the purchases plan; cumulative rows sum the month columns only;
        51–53 repeat ТАБЛИЦА 13 (the cumulative columns K / Q / W of it are the quarters)."""
        import re
        from bp import cash, misc
        wb = load_workbook(self.build)
        rows, purch, forms = self.registry["cash_rows"], self.registry["purch"], self.registry["forms"]
        visible = (cash.CASH_M, cash.CASH_Y, misc.F51, misc.F52, misc.F53, misc.F55, misc.F47, misc.F48, misc.F49, misc.ZP, misc.TRUD)
        for name in visible:
            self.assertEqual(wb[name].sheet_state, "visible", name)
        self.assertEqual(wb[cash.PURCH].sheet_state, "hidden")
        ws = wb[cash.CASH_M]
        self.assertEqual(ws[f"G{rows['revenue']}"].value, f"={ref(cash.REV75, 'V29')}")
        self.assertEqual(ws[f"K{rows['revenue_c']}"].value, f"=I{rows['revenue_c']}+K{rows['revenue']}")  # month by month: no quarter column inside a range
        self.assertIn(q(sources.ASM), ws[f"G{rows['subsidy']}"].value)  # monthly state support: the quarterly series of the assumptions / 3
        self.assertTrue(ws[f"G{rows['subsidy']}"].value.endswith("/3"))
        self.assertIn(q(cash.T13), ws[f"C{rows['payroll']}"].value)
        self.assertIn(q(cash.PURCH), ws[f"G{rows['purch']}"].value)
        self.assertIn(q(sources.ASM), ws[f"D{rows['cash0']}"].value)
        helper = wb[cash.PURCH]
        first, last, key_col = purch["first"], purch["last"], get_column_letter(cash.P_KEY)
        self.assertIn(f"${key_col}${first}:${key_col}${last}", helper[f"G{purch['rows']['zoo']}"].value)
        repair = [it for it in purch["items"] if it[1] == "eng" and str(it[2]).strip() in cash.REPAIR_CATEGORIES]
        self.assertTrue(repair)
        for n, it in enumerate(purch["items"]):
            expected = cash.REPAIR if it in repair else None  # an empty string is stored as an empty cell
            self.assertEqual(helper[f"{cash.P_GROUP}{first + n}"].value, expected)
        for name in (cash.CASH_M, cash.CASH_Y, misc.F51, misc.F52, misc.F53, misc.F55, misc.F49, misc.ZP):
            for row in wb[name].iter_rows():
                for c in row:
                    if isinstance(c.value, str) and c.value.startswith("="):
                        self.assertIsNone(re.search(r"\[\d+\]", c.value), f"{name}!{c.coordinate}")
                        self.assertNotIn("#REF!", c.value, f"{name}!{c.coordinate}")
        f51, f55, f52 = forms["51"], forms["55"], forms["52"]
        ws = wb[misc.F51]
        self.assertEqual(ws[f"E{f51['total']}"].value, f"={q(misc.T13)}!E79")
        self.assertEqual(ws[f"E{f51['rest']}"].value, f"=E{f51['mz']}-" + "-".join(f"E{k}" for k in f51["kinds"]))
        self.assertIn(q(misc.FEED), ws[f"E{f51['feeds']}"].value)  # purchased feeds by the share of the feed sheet
        self.assertIn(q(misc.MTZ24), ws[f"E{f51['own_feed']}"].value)
        self.assertTrue(ws[f"D{f51['kinds'][0]}"].value == "х" and ws[f"F{f51['kinds'][0]}"].value.startswith("=IF(OR(N("))  # no sum of "х"
        ws = wb[misc.F52]
        self.assertEqual(ws[f"F{f52['va']}"].value, f"={q(misc.T13)}!Q63")  # I полугодие is the column Q
        self.assertEqual(ws[f"G{f52['va']}"].value, f"={q(misc.T13)}!W63")  # 9 месяцев is the column W
        ws = wb[misc.F55]
        self.assertEqual(ws[f"F{f55['vat']}"].value, f"=F{f55['accrued']}-F{f55['credit']}")
        self.assertIn(f"SUM({q(cash.PURCH)}!H{purch['rows']['all']}:S{purch['rows']['all']})-SUM(", ws[f"F{f55['materials']}"].value)
        self.assertIn("SUMIFS", wb[misc.F49][f"F{forms['49']['engineering']}"].value)
        self.assertEqual(wb[misc.F47][f"C{forms['47']['total'] - 2}"].value, 1)  # the trailer: one unit
        self.assertEqual(wb[misc.F47][f"D{forms['47']['total'] - 2}"].value, 500)
        net_formula = wb[misc.DBST][f"G{forms['dbst']['net']}"].value  # net profit = profit + 3 incomes − 4 expenses of the bridge
        self.assertTrue(net_formula.startswith(f"=G{forms['dbst']['profit']}+"), net_formula)
        self.assertEqual(net_formula.count("/3"), 7)
        self.assertIn(q(sources.ASM), net_formula)
        # the sheets kept from the source do not follow the sheets rebuilt for 2027: their references are frozen
        self.assertEqual(self.registry["frozen_no_value"], [])
        z26 = wb[cash.CASH_26]
        self.assertEqual(z26["C37"].value, 10482)
        self.assertAlmostEqual(z26["M48"].value, 55.3, places=6)
        self.assertEqual(z26["C50"].value, 219.8)
        self.assertEqual({x.split("!")[0] for x in self.registry["frozen"]}, {"баланс д и р помес 2026", "121", "Лист4", "ВП", "Лист9"})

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
