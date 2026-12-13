"""Tests of the business-plan builder: pure helpers and an end-to-end build of the workbook.

run: python -I -m unittest discover -s scripts/tests -t .
"""
import json
import re
import subprocess
import sys
import unittest
from collections import defaultdict
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "scripts"))

from bp import sources  # noqa: E402
from bp import summary  # noqa: E402
from bp.common import q, ref  # noqa: E402
import hc_scenarios as hc  # noqa: E402
import split_workbook  # noqa: E402

SRC = ROOT / "inputs" / "bp2027.xlsx"
CALC = ROOT / "inputs" / "calc4" / "calc_v2.xlsx"  # the calculator of the branch of 08.12.2026
VP_SRC = ROOT / "inputs" / "dop" / "vp2026.xlsx"  # the expected gross output of 2026 of the branch
EXAMPLE = ROOT / "inputs" / "dop" / "mz_analiz.xlsx"  # the example of the customer: the material costs by article
TMP = ROOT / "work" / "test"
PY = sys.executable
YELLOW = "FFFFFFCC"


class PureHelpers(unittest.TestCase):
    def _check_wages(self, hc):
        wages = sources.calibrate_wages(hc)
        self.assertEqual(len(wages), 12)
        fund = 0.0
        count = 0.0
        targets = iter(sources.WAGE_TARGET_CUM)
        for i, w in enumerate(wages):
            fund += hc[i] * w / 1000
            count += hc[i]
            if i % 3 == 2:
                self.assertAlmostEqual(fund / count * 1000, next(targets), delta=0.5)

    def test_calibrated_wages_hit_quarterly_targets(self):
        self._check_wages(sources.HC_2027)
        self.assertAlmostEqual(sources.payroll_fund(sources.HC_2027), 6462.7, delta=0.1)

    def test_calibrated_wages_follow_any_headcount_path(self):
        """The wages are calibrated to the same quarterly targets whatever the headcount path is: the fund is proportional to it."""
        for total in (154.0, 160.0, 172.0, 180.0):
            hc = sources.headcount_path(total)
            self.assertAlmostEqual(sum(hc) / 12, total, delta=0.001)
            self._check_wages(hc)
            self.assertAlmostEqual(sources.payroll_fund(hc) / sources.payroll_fund(), total / sources.HC_TOTAL_2027, delta=0.002)

    def test_monthly_investments_sum_to_the_control_total(self):
        self.assertAlmostEqual(sum(sources.INVEST_MONTH), 12412.0, delta=0.001)

    def test_headcount_quarterly_averages(self):
        """The average headcount of 2027 is the revised figure (165; the form of 08.12.2026 held 172): the monthly path is the
        shape of the previous path (181,7 on the average) scaled to it; the quarterly averages are the means of the months."""
        self.assertEqual(sources.HC_TOTAL_2027, 165)
        self.assertAlmostEqual(sum(sources.HC_2027) / 12, sources.HC_TOTAL_2027, delta=0.001)
        for qi, expected in enumerate(sources.HC_Q_CUM):
            months = sources.HC_2027[: 3 * (qi + 1)]
            self.assertEqual(round(sum(months) / len(months), 1), expected)
        scale = sources.HC_TOTAL_2027 * 12 / sum(sources.HC_PATH)
        for month, presentation in zip(sources.HC_2027[:-1], sources.HC_PATH[:-1]):  # the last month takes the rounding residue
            self.assertAlmostEqual(month / presentation, scale, delta=0.001)

    def test_headcount_revision_keeps_the_revenue_per_worker_above_2026(self):
        """The condition of the approval (the leading economist of the branch, 13.12.2026): the revenue per a worker of 2027 is
        not below the estimate of 2026 with a margin — the form of 08.12.2026 failed it (98,4 %); the path starts at the actual
        level of October–November 2026 and keeps the seasonal hiring."""
        self.assertEqual((sources.HC_FORM_2027, round(sources.rev_emp_rate(sources.HC_FORM_2027), 1)), (172, 98.4))
        self.assertEqual(sources.headcount_path(sources.HC_FORM_2027)[0], 166.3)  # «вряд ли стартанёт с 166,3 человек»
        self.assertGreaterEqual(sources.rev_emp_rate(sources.HC_TOTAL_2027), sources.REV_EMP_MIN * 100)
        self.assertLess(sources.HC_TOTAL_2027, hc.max_headcount())
        self.assertEqual(round(sources.rev_emp_rate(sources.HC_TOTAL_2027), 1), 102.6)
        jan, top = sources.HC_2027[0], max(sources.HC_2027)
        self.assertLessEqual(abs(jan - 160.5), 1.5)  # about the monthly level of October–November 2026 by the figure of 154,7
        self.assertEqual((sources.HC_2027.index(top), round(top - jan, 1)), (8, 8.2))  # September: +8,2 to January
        # the value added of the form stays; its part per a worker grows with the cut
        self.assertEqual(round(sources.VA_TOTAL_2027 / sources.HC_TOTAL_2027 * sources.HC_TOTAL_2027), 4780)
        self.assertGreater(sources.VA_TOTAL_2027 / sources.HC_TOTAL_2027, sources.VA_TOTAL_2027 / sources.HC_FORM_2027)

    def test_scenario_table(self):
        """scripts/hc_scenarios.py: the form of 08.12.2026 reproduces the figures of the economist; a lower headcount raises the
        revenue per a worker and lowers the payroll; the thresholds are the inverse of the rate."""
        form, plan = hc.scenario(sources.HC_FORM_2027), hc.scenario(sources.HC_TOTAL_2027)
        self.assertEqual((form["jan"], form["dec"], round(form["rev_emp"], 1)), (166.3, 173.8, 103.3))
        self.assertEqual((round(form["rev_emp_rate"], 1), round(form["hc_rate"], 1), round(form["labour_delta"], 1)), (98.4, 111.7, 0.0))
        self.assertEqual((round(plan["rev_emp_rate"], 1), round(plan["hc_rate"], 1), round(plan["fund"], 1)), (102.6, 107.1, 6462.7))
        self.assertEqual((round(plan["jan"], 1), round(plan["rev_emp_rate_actual"], 1), round(plan["va_emp"], 1)), (159.6, 101.7, 29.0))
        self.assertAlmostEqual(plan["k_wage"], round(plan["rev_emp_rate"], 1) / 109.8, delta=0.001)
        self.assertLess(plan["fund"], form["fund"])
        self.assertLess(plan["labour_delta"], 0)
        self.assertAlmostEqual(hc.max_headcount(1.02), 166.0, delta=0.05)
        self.assertAlmostEqual(hc.max_headcount(109.8 / 100), 154.2, delta=0.05)  # the coefficient to the wage above 1: below the fact
        text = hc.render([sources.HC_FORM_2027, sources.HC_TOTAL_2027])
        self.assertEqual(text.count("\n"), len(hc.NOTES) + 2)  # the head, two rows and the notes
        self.assertIn("98.4 %", text)

    def test_quarterly_paths_keep_the_year_of_the_form(self):
        """The form holds the year figures only: the net profit by quarter follows the cumulative profit from sales of the plan,
        the value added per a worker keeps the seasonality of the estimate of 2026; both end with the year of the form."""
        self.assertEqual(sources.net_path([50, 120, 300, 400]), [38.0, 91.2, 228.0, 304.0])
        va26 = [13.5, 28.5, 31.2, 23.6]
        path = sources.va_emp_path(va26)
        self.assertEqual(round(path[3] * sources.HC_TOTAL_2027, 6), sources.VA_TOTAL_2027)  # the year × the headcount = the form
        rate = sources.VA_TOTAL_2027 / sources.HC_TOTAL_2027 / va26[3] * 100  # 122,8 % after the revision of the headcount (117,8 % at 172)
        for a, b in zip(va26, path):  # one rate for every period; the rounding to 0,1 takes up to 0,3 p.p. of the first quarter
            self.assertAlmostEqual(b / a * 100, rate, delta=0.3)
        self.assertEqual((sources.form_value("milk_total", 2027), sources.form_value("milk_yield", 2027)), (9371, 7854))
        # in МОЛОКО 19 the yield is the gross milk yield less the milk fed to the calves, per a cow: 7 854 kg as in the form
        self.assertEqual(round((9371 - 103.2909) / 1180 * 1000), sources.form_value("milk_yield", 2027))
        self.assertEqual((sources.form_value("adg", 2026), sources.form_value("feed_total", 2027)), (725, 14256))

    def test_text_columns_never_split_a_number(self):
        """The columns of the tables of the Word text: the width of the text; a numeric column holds its longest figure and the
        longest word of its bold header; the header is broken into lines by whole words."""
        import bp_text
        header = ["Показатель", "Сумма,\nтыс. руб.", "2027 к 2026, %"]
        rows = [["Выручка", "17\u00a0332,1", "105,8"], ["Привес", "1\u00a0111\u00a0117,6", "7"]]
        widths = bp_text.column_widths(header, rows, "lrr", 11)
        self.assertEqual(sum(widths), bp_text.TEXT_WIDTH)
        self.assertEqual(widths[1], int(11 * bp_text.HALF_EM * 11 * 20) + bp_text.CELL_MARGINS)  # the longest figure
        self.assertEqual(widths[2], int(5 * bp_text.BOLD_EM * 11 * 20) + bp_text.CELL_MARGINS)  # the longest word of the header
        self.assertGreaterEqual(widths[0], int(10 * bp_text.HALF_EM * 11 * 20) + bp_text.CELL_MARGINS)  # «Показатель» fits
        self.assertIsNone(bp_text.column_widths(header, rows, "lrr", 40))  # too large for the text width
        self.assertEqual(bp_text.wrap("Сбор, т\n2026 г. (оценка)", 5), "Сбор,\nт\n2026\nг.\n(оценка)")
        self.assertEqual(bp_text.wrap("Обеспеченность, %", 40), "Обеспеченность, %")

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

    def test_python_twin_of_the_live_text_formats_as_excel_text(self):
        """fmt_ru / render_text: the wording of the Word document is the wording of the sheet with Russian numbers."""
        from bp import justify
        fmt, num = justify.fmt_ru, justify.NUM
        self.assertEqual(fmt(212.85, num), "212,9")  # half away from zero on the decimal representation
        self.assertEqual(fmt(17332.1272, num), "17\u00a0332,1")
        self.assertEqual(fmt(-2566.4, num), "-2\u00a0566,4")
        self.assertEqual(fmt(1180, "0"), "1180")  # no grouping in the code — no separator
        self.assertEqual(fmt(56.24, "0.00"), "56,24")
        self.assertEqual(fmt(0.05757, "+0.0%;-0.0%;0.0"), "+5,8%")
        self.assertEqual(fmt(0.0, "+0.0%;-0.0%;0.0"), "0,0%")
        self.assertEqual(fmt(-0.001, "+#,##0.0;-#,##0.0;0.0"), "0,0")  # rounded to zero: without a sign
        self.assertEqual(fmt(-0.244, "+0.0%;-0.0%;0.0"), "-24,4%")  # a ratio, as in the {key%} placeholders
        self.assertEqual((fmt("х", num), fmt(None, num)), ("х", "х"))
        data = {"revenue": (16387, 17332.1272), "hc": (154, sources.HC_TOTAL_2027)}
        value = lambda name: data[name.split("@")[0]][0 if name.endswith("@0") else 1]
        self.assertEqual(justify.render_text("Численность {hc%} при выручке {revenue} тыс. руб. ({revenue%}).", value),
                         "Численность +7,1 % при выручке 17\u00a0332,1 тыс. руб. (+5,8 %).")  # 165 to 154: the revised headcount
        self.assertEqual(justify.render_text("{revenue@0} → {revenue} ({revenueΔ})", value), "16\u00a0387,0 → 17\u00a0332,1 (+945,1)")
        self.assertEqual(justify.render_text("{hc#} % к средней", value), "107,1 % к средней")
        with self.assertRaises(ValueError):
            justify.render_text("{hcΔ}", lambda name: "х")
        sheet = justify.Sheet.__new__(justify.Sheet)
        sheet.blocks = [{"key": "t", "cols": (), "raw": []}]
        with self.assertRaises(TypeError):
            sheet.row("k", "label", "ед.", 1, 2, "the text passed positionally")  # the text goes through text=
        sheet.row("k", "label", "ед.", 1, 2, text="ok")
        self.assertEqual(sheet.blocks[0]["raw"][0]["growth"], justify.RATE)

    def test_growth_registry_maps_every_listed_row(self):
        """Each row of a growth column of the forms maps to an existing justified row (the build raises on an unknown key)."""
        from bp import justify
        forms = {"51": {"total": 6, "mz": 7, "rest": 8, "kinds": [14], "feeds": 9, "own_feed": 15, "var": 30,
                                                    "fixed": 31},
                                                "52": {"va": 9, "hc": 10, "va_emp": 11}, "53": {"dep": 10, "inv": 17},
                                                "55": {"vat": 6, "accrued": 7, "credit": 8, "materials": 9, "capex": 11, "profit": 17,
                                                       "soc": 26, "total": 31},
                                                "49": {"total": 6, "livestock": 15, "engineering": 16},
                                                "dbst": {"rev": 7, "vp": 24, "ros": 18, "ros_sales": 19}, "zp": {"hc": 7, "share": 21}}
        mz = {"col": "AL", "mz_rows": list(range(7, 21)), "zt_articles": list(range(8, 22)), "rest": 22,
              "zt_elements": {"labor": 24, "contrib": 26, "mz_depr": 28, "mz_insurance": 30, "mz_other_services": 31,
                              "mz_travel": 32, "mz_other": 33}}
        sources = justify.growth_sources({}, forms, mz)
        self.assertEqual(len(sources), 21)
        for src in sources:
            self.assertTrue(set(src["map"]) <= set(src["rows"]), src["short"])
            self.assertTrue(set(src["diff"]) <= set(src["rows"]), src["short"])
        by_short = {src["short"]: src for src in sources}
        self.assertEqual(by_short["ВП2026"]["map"][16], "vpw_triticale")  # the growth cells of the gross output by product
        self.assertEqual(by_short["СВОД 20"]["map"][13], "density_herd")  # head per 100 ha, not the herd
        self.assertEqual(by_short["табл. 28"]["map"][6], "feed_milk")  # the feed units per a tonne of milk
        self.assertEqual(by_short["МАТЗАТРАТЫ"]["map"][7], "mz_feeds")  # the material costs by article, January–December
        self.assertEqual(by_short["ЗАТРАТЫ"]["map"][28], "mz_depr")
        self.assertEqual(len(justify.growth_sources({}, forms, None)), 19)  # without the example of the customer
        self.assertEqual(by_short["денеж. бюджет"]["map"], {})  # no cash rows: the monthly source is taken from the build registry
        self.assertIn((summary.S68, 49), [(summary.S68, r) for r in by_short["6.8"]["diff"]])  # profitability: p.p., not %


@unittest.skipUnless(SRC.exists() and CALC.exists() and VP_SRC.exists(), "source files are not available")
class EndToEnd(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        TMP.mkdir(parents=True, exist_ok=True)
        cls.build = TMP / "build.xlsx"
        subprocess.run([PY, "-I", str(ROOT / "scripts" / "bp_build.py"), str(SRC), str(CALC), str(cls.build)]
                       + ([str(EXAMPLE)] if EXAMPLE.exists() else []), check=True, capture_output=True)
        cls.registry = json.loads(cls.build.with_suffix(".registry.json").read_text(encoding="utf-8"))

    def test_registry_references_every_key_used_by_the_forms(self):
        asm = self.registry["asm"]
        for key in ("rev_total", "vp_cur_m", "output_m", "va_m", "mat_m", "invest_m", "hc", "wage", "subsidy", "help_total"):
            self.assertIn(key, asm)
        facts = self.registry["facts"]
        for key in ("rev", "cost", "profit", "net", "wage", "hc", "rev_emp", "va_emp", "va", "output", "pay_list", "taxes"):
            self.assertIn(key, facts["row"])

    def test_yellow_sheets_change_only_the_cells_of_the_form(self):
        """The production programme (the yellow sheets) is brought to the form by bp/programme.py (the decision of the user of
        2026-12-09): against the source file only the cells it returns differ — a dozen formulas of the gross milk yield by
        month and the typed figures of the form. Every other cell of every yellow sheet is as it was."""
        edits = self.registry["programme"]
        orig, built = load_workbook(SRC), load_workbook(self.build)
        changed = defaultdict(dict)
        for ws in orig.worksheets:
            if ws.sheet_properties.tabColor is None or str(ws.sheet_properties.tabColor.rgb) != YELLOW:
                continue
            other = built[ws.title]
            for r in range(1, max(ws.max_row, other.max_row) + 1):
                for c in range(1, max(ws.max_column, other.max_column) + 1):
                    if ws.cell(r, c).value != other.cell(r, c).value:
                        changed[ws.title][other.cell(r, c).coordinate] = other.cell(r, c).value
        self.assertEqual(dict(changed), edits)
        self.assertEqual(sorted(edits), sorted(["МОЛОКО 19", "ПРИВЕС 18", "СВОД ПРОИЗВОДСТВО 20", "ЗАГОТОВКА  КОРМОВ КОРМОЕДИНИЦ",
                                               "РАСТЕНИЕВОДСТВО 4"]))
        self.assertEqual(len(edits["МОЛОКО 19"]), 12)  # the months of the plan only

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

    def test_summary_forms_read_the_programme_sheets(self):
        """The production rows of 6.8 / ТАБЛИЦА 13 keep the formulas of the source: they read the sheets of the production
        programme, which bp/programme.py brings to the form. The feed units are the figures of the form; their half-year and
        nine months follow the seasonal structure of the physical harvest."""
        from bp import summary
        asm, wb, src_wb = self.registry["asm"], load_workbook(self.build), load_workbook(SRC)
        s68, t13, src = wb[summary.S68], wb[summary.T13], src_wb[summary.S68]
        for addr in ("D8", "E8", "F8", "I8", "D9", "E9", "F9", "I9", "E13", "F13", "I13", "E14", "F14", "I14", "D24", "E24", "J8", "J9"):
            self.assertEqual(s68[addr].value, src[addr].value, addr)  # the formulas of the source, untouched
        for r, key in ((35, "feed_total"), (36, "feed_head")):
            row = asm["form_" + key]
            self.assertEqual((s68[f"D{r}"].value, s68[f"E{r}"].value),
                             (f"={ref(sources.ASM, f'$C${row}')}", f"={ref(sources.ASM, f'$D${row}')}"), key)
        self.assertEqual(s68["I35"].value, "=E35")
        self.assertEqual(s68["G35"].value, f"=ROUND($E$35*({src['G35'].value[1:]})/SUM({q(summary.ZAKL)}!D4:D7),1)")
        self.assertEqual(s68["G36"].value, "=ROUND($E$36*G35/$E$35,1)")
        for addr in ("E12", "G12", "I12", "E13", "E18", "E19"):  # the plan columns: the formulas of the source
            self.assertEqual(t13[addr].value, src_wb[summary.T13][addr].value, addr)
        self.assertEqual(t13["D25"].value, f"={ref(summary.R4, 'C19')}+{ref(summary.R4, 'C38')}")  # the estimate instead of 1 175
        self.assertEqual(t13["AB19"].value, f"={ref(summary.M19, 'O24')}")  # December = the sales of December in table 19
        self.assertEqual(t13["D12"].value, f"={ref(summary.M19, 'J26')}")  # the estimate of 2026 instead of the stale typed 8 668
        for r in summary.NO_PLAN_ROWS:
            self.assertEqual(wb[summary.VP][f"L{r}"].value, "х")

    def test_gross_output_takes_the_estimate_of_2026_from_the_branch_file(self):
        """ВП2026: the comparable prices and the quantities of the estimate of 2026 are those of the expected gross output of the
        branch; the plan by product = the quantity of the programme x the price x the index of the industry."""
        from bp import summary
        asm, wb = self.registry["asm"], load_workbook(self.build)
        src, vp = load_workbook(VP_SRC, data_only=True)[summary.VP_SRC_SHEET], wb[summary.VP]
        for r in range(14, 39):
            if r in (19, 34):
                continue  # soya stands in two rows of the file: the estimate of 2026 is summed up in the first one
            self.assertEqual(vp[f"B{r}"].value, src[f"B{r}"].value, f"B{r}")
            self.assertEqual(vp[f"I{r}"].value, f"=H{r}*B{r}/1000")
            self.assertEqual(vp[f"H{r}"].value, src[f"J{r}"].value if isinstance(src[f"J{r}"].value, (int, float)) else 0, f"H{r}")
        self.assertEqual((vp["H19"].value, vp["H34"].value), (src["J19"].value + src["J34"].value, 0))
        self.assertEqual(vp["B9"].value, 1232.62)
        self.assertEqual((vp["H9"].value, vp["I9"].value), (8883.5, "=H9*B9/1000"))
        self.assertEqual(vp["J9"].value, f"={ref(summary.S68, 'E8')}")  # the milk of the plan: the gross yield of the form
        self.assertEqual(vp["K9"].value, f"=J9*B9*{ref(sources.ASM, f'$C${asm['vp_idx_liv']}')}/1000")
        self.assertEqual(vp["K15"].value, f"=J15*B15*{ref(sources.ASM, f'$C${asm['vp_idx_crop']}')}/1000")
        self.assertEqual(vp["L40"].value, '=IF(OR(N(I40)<=0,N(K40)<=0),"х",ROUND(K40/I40*100,1))')
        self.assertEqual(vp["A12"].value, "Прочая продукция (1,6%)")
        asm_ws = wb[sources.ASM]
        self.assertIn(f"{q(summary.VP)}!$J$14:$J$38,{q(summary.VP)}!$B$14:$B$38", asm_ws[f"C{asm['vp_idx_crop']}"].value)
        self.assertIn(f"{q(summary.VP)}!$J$9:$J$10,{q(summary.VP)}!$B$9:$B$10", asm_ws[f"C{asm['vp_idx_liv']}"].value)

    def test_facts_give_the_profit_by_industry_of_the_form(self):
        """The estimate of 2026 by product: the profit of crop growing (187) and of livestock (159) is that of the form; the costs
        of milk and cattle keep the proportion of the branch estimate (one factor), the other sales take the remainder."""
        fx, ws = self.registry["facts"], load_workbook(self.build)[sources.FACT]
        bp, k = fx["by_product"], fx["row"]["cost_factor"]
        milk, meat, works = bp["milk"]["row"], bp["meat"]["row"], bp["works"]["row"]
        self.assertEqual((ws[f"C{fx['row']['profit_crop']}"].value, ws[f"C{fx['row']['profit_liv']}"].value), (187.0, 159.0))
        self.assertEqual(ws[f"C{k}"].value, f"=(F{milk}+F{meat}-$C${fx['row']['profit_liv']})/(B{milk}*0.9306+B{meat}*7.8)")
        self.assertEqual(ws[f"G{milk}"].value, f"=ROUND(B{milk}*0.9306*$C${k},1)")
        self.assertEqual(ws[f"G{meat}"].value, f"=ROUND(B{meat}*7.8*$C${k},1)")
        self.assertIn(f"$C${fx['row']['profit']}-$C${fx['row']['profit_crop']}-$C${fx['row']['profit_liv']}", ws[f"D{works}"].value)
        self.assertEqual(ws[f"D{bp['control_industry']['row']}"].value, f"=H{bp['crops']['row']}-$C${fx['row']['profit_crop']}")

    def test_payroll_plan_keeps_the_estimate_of_2026_and_the_plan_of_2027_only(self):
        """«ПЛАН ПО ЗП» holds two blocks — the estimate of 2026 at the top of the sheet and the plan of 2027 with the growth lines
        to it; the blocks of 2023 and 2025 of the source file are gone."""
        from bp import labor
        zp, wb = self.registry["zp"], load_workbook(self.build)
        ws = wb[labor.PZP]
        self.assertEqual((zp["y2026"]["hc"], zp["y2027"]["hc"]), (labor.PZP_26 + 1, labor.PZP_27 + 1))
        self.assertIn("2026 году (оценка)", ws["A2"].value)
        self.assertIn("2027 году (план)", ws[f"A{labor.PZP_27 - 1}"].value)
        years = [ws[f"A{r}"].value for r in range(1, 40)]
        self.assertEqual([y for y in years if y in (2023, 2024, 2025)], [])
        self.assertTrue(all(c.value is None for r in range(labor.PZP_27 + 22, 80) for c in ws[r]))  # nothing below the signatures
        self.assertTrue(ws.print_area.startswith(f"{q(labor.PZP)}!$A$2:"))
        self.assertEqual(ws[f"Y{labor.PZP_27 + 11}"].value, f"=ROUND((Y{labor.PZP_27 + 2}/Y{labor.PZP_26 + 2}*100),1)")  # the wage of 2027 to the wage of 2026

    def test_quarterly_paths_are_live_formulas(self):
        """On the assumptions sheet the quarterly paths are formulas (not typed figures): the net profit — through the cumulative
        profit from sales of 7.7, the value added per a worker — through the estimate of 2026; the year is the figure of the form."""
        from bp import core
        asm, facts, wb = self.registry["asm"], self.registry["facts"], load_workbook(self.build)
        ws, plan, fact = wb[sources.ASM], q(core.PLAN77), q(sources.FACT)
        total = ref(sources.ASM, f"$C${asm['net_total']}")
        self.assertEqual(ws[f"C{asm['net_q']}"].value, f"=ROUND({total}*{plan}!E46/{plan}!T47,1)")
        self.assertEqual(ws[f"E{asm['net_q']}"].value, f"=ROUND({total}*{plan}!P47/{plan}!T47,1)")
        self.assertEqual(ws[f"F{asm['net_q']}"].value, f"={total}")
        va, row = ref(sources.ASM, f"$C${asm['va_emp']}"), facts["qrow"]["va_emp"]
        self.assertEqual(ws[f"C{asm['va_emp_q']}"].value, f"=ROUND({fact}!B{row}*{va}/{fact}!E{row},1)")
        self.assertEqual(ws[f"F{asm['va_emp_q']}"].value, f"={va}")
        for key in ("net_q", "va_emp_q"):  # calculated cells are not marked as inputs
            self.assertTrue(all(ws[f"{col}{asm[key]}"].fill.fgColor.rgb in (None, "00000000") for col in "CDEF"), key)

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
        self.assertEqual(t13["I11"].value, f"=ROUND(H11*AF11*{ref(sources.ASM, f'$C${self.registry['asm']['vp_idx_crop']}')}/1000,1)")
        self.assertTrue(wb[crops.BAL]["F36"].value.startswith("=IF("))

    def test_livestock_forms_bind_the_unit_costs_to_the_core_forms(self):
        """Milk cost and cost of the live weight come from table 7.4; МТЗ 24 reads the cost sheet 25."""
        from bp import livestock
        wb = load_workbook(self.build)
        for name in (livestock.C25, livestock.W26, livestock.MTZ24):
            self.assertEqual(wb[name].sheet_state, "visible", name)
        c25 = wb[livestock.C25]
        self.assertEqual(c25["W9"].value, f"={ref(livestock.COST74, 'I18')}")
        self.assertEqual(c25["U9"].value, f"={ref(summary.S68, 'E8')}")  # the gross yield of the form, as in 6.8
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

    def test_feed_forms_follow_the_requirement_and_the_product_balance(self):
        """ТАБЛИЦА 28 / 29 (not yellow): the unit rates and the requirement come from the feed requirement sheet, the stocks and
        the purchases of hay — from the product balance; the coverage is calculated (in the draft it was 100 % by construction)."""
        from bp import livestock
        wb = load_workbook(self.build)
        t28, t29 = wb[livestock.T28], wb[livestock.T29]
        self.assertEqual((t28.sheet_state, t29.sheet_state), ("visible", "visible"))
        self.assertIn(ref(livestock.FEED, "C17"), t28["E6"].value)
        self.assertIn(ref(livestock.FEED, "C32"), t28["F7"].value)
        self.assertIn(ref(sources.FACT, "$C$"), t28["C6"].value)  # the totals of 2026: the unit rate × the output of the estimate
        self.assertEqual(t28["G6"].value, '=IF(OR(N(D6)<=0,N(E6)<=0),"х",ROUND(E6/D6*100,1))')
        self.assertEqual(t29["C6"].value, "=SUM(C7:C8)")
        self.assertIn(ref(livestock.BAL, "E24"), t29["F14"].value)  # hay: the harvest and the purchase up to the requirement
        self.assertIn("MIN(100", t29["J14"].value)
        self.assertIn("MIN(C14", t29["G14"].value)
        self.assertIn(ref(livestock.BAL, "C25"), t29["E15"].value)

    def test_material_costs_by_article_in_the_context_of_months(self):
        """The example of the customer: 14 articles, the periods from the start of the year. January–October of 2026 — its actual
        amounts, the totals of the years — ТАБЛИЦА 13; the monthly material costs of the assumptions follow the articles."""
        from bp import mz, summary
        if not EXAMPLE.exists():
            self.skipTest("the example of the customer is not available")
        example = mz.read_example(EXAMPLE)
        self.assertEqual(example[mz.MZ]["Корма"][::9], [775.0, 14405.0])  # January and January–October
        self.assertEqual(example[mz.ZATR]["Оплата труда"][-1], 4740.0)  # the second sheet has other columns
        self.assertEqual(example[mz.ZATR]["Амортизация"][-1], 4540.0)
        wb = load_workbook(self.build)
        info = self.registry["mz"]
        self.assertEqual(sorted(info["sheets"]), sorted([mz.MZ, mz.ZATR]))
        calc = wb[info["calc"]]
        self.assertEqual(calc.sheet_state, "visible")
        self.assertEqual(calc["C6"].value, 775)  # typed as in the example
        self.assertEqual(calc["M7"].value, "=C7")  # the months are the differences of the cumulative periods
        self.assertEqual(calc["N7"].value, "=D7-C7")
        self.assertIn(summary.T13, calc["Y21"].value)  # the estimate of 2026 — ТАБЛИЦА 13
        self.assertIn(summary.ASM, calc["AC21"].value)  # the plan of 2027 — the assumptions (ТАБЛИЦА 13 follows this sheet)
        self.assertIn("AB$22", calc["AB10"].value)  # one coefficient brings every article to the total
        table = wb[mz.MZ]
        self.assertEqual(table["C7"].value, f"={q(info['calc'])}!M6")
        self.assertEqual(table["AL7"].value, '=IF(N(AJ7)=0,"х",ROUND(AK7/AJ7*100,1))')  # the growth of January–December
        self.assertIn(q(summary.ASM), wb[summary.T13]["G84"].value)  # ТАБЛИЦА 13 takes the months from the assumptions
        asm = wb[summary.ASM]
        self.assertEqual(asm[f"C{self.registry['asm']['mat_m']}"].value, f"={q(info['calc'])}!AD20")

    @unittest.skipUnless(EXAMPLE.exists(), "the example of the customer is not available")
    def test_split_keeps_the_sheets_of_the_source_and_hides_the_appended_rows(self):
        """The main workbook: the sheets of the source (names, order, visibility), no references to the calculation sheets, the
        service rows appended by the builder hidden, the titles and the signatures kept. The calculation workbook: the whole model.
        The third workbook: the material costs by article alone."""
        import zipfile
        from bp import mz
        main_path, calc_path, mz_path = TMP / "main_split.xlsx", TMP / "calc_split.xlsx", TMP / "mz_split.xlsx"
        res = subprocess.run([PY, "-I", str(ROOT / "scripts" / "split_workbook.py"), str(self.build), str(self.build), str(SRC),
                              str(main_path), str(calc_path), str(mz_path)], capture_output=True)
        self.assertEqual(res.returncode, 0, res.stderr.decode("utf-8", "replace")[-1500:])
        src = load_workbook(SRC)
        main = load_workbook(main_path)
        self.assertEqual(main.sheetnames, src.sheetnames)
        self.assertTrue(all(main[n].sheet_state == src[n].sheet_state for n in src.sheetnames))
        calc_sheets = [n for n in load_workbook(self.build).sheetnames if n not in src.sheetnames]
        self.assertEqual(sorted(calc_sheets), sorted(["К_ФАКТ 2026", "К_ДОПУЩЕНИЯ 2027", "К_ЗАКУПКИ 2027", "ОБОСНОВАНИЕ ТЕМПОВ", mz.CALCMZ,
                                                      mz.MZ, mz.ZATR, "ВЫРУЧКА 2027", "СЕБЕСТОИМОСТЬ 2027", "ПРИБЫЛЬ ОТ РЕАЛИЗАЦИИ 2027"]))
        pattern = split_workbook.references(calc_sheets)
        left = [f"{w.title}!{c.coordinate}" for w in main.worksheets for row in w.iter_rows() for c in row
                if isinstance(c.value, str) and c.value.startswith("=") and pattern.search(c.value)]
        self.assertEqual(left, [])
        self.assertIsInstance(main["ТАБЛИЦА 28"]["C6"].value, (int, float))  # the value instead of the formula to К_ФАКТ 2026
        self.assertTrue(main["ОСНОВНЫЕ ПОКАЗАТЕЛИ 6.8"]["D61"].value.startswith("='ТАБЛИЦА 13'"))  # a reference inside the file stays
        hidden = {w.title: [r for r, d in w.row_dimensions.items() if d.hidden] for w in main.worksheets}
        self.assertTrue(set(range(30, 35)) <= set(hidden["ЖИВОЙ ВЕС 26"]))  # the control rows and the rates of the draft
        self.assertNotIn(61, hidden["ОСНОВНЫЕ ПОКАЗАТЕЛИ 6.8"])  # the indicator row of the technical spec stays
        self.assertFalse(any(main["ПРИБЫЛЬ 54"].row_dimensions[r].hidden for r in (38, 39, 40)))  # the signatures stay
        calc = load_workbook(calc_path)
        self.assertEqual(len(calc.sheetnames), len(src.sheetnames) + len(calc_sheets))
        self.assertTrue(all(calc[n].sheet_state == "visible" for n in calc_sheets))
        self.assertIn(mz.MZ, calc.sheetnames)  # the tables stay in the calculation workbook too
        # the material costs by article as a workbook of their own: three sheets, no references to the model, values instead
        mz_wb = load_workbook(mz_path)
        mz_sheets = (mz.MZ, mz.ZATR, mz.CALCMZ)
        self.assertEqual(mz_wb.sheetnames, list(mz_sheets))
        model = split_workbook.references([n for n in calc.sheetnames if n not in mz_sheets])
        formulas = [c.value for ws in mz_wb.worksheets for row in ws.iter_rows() for c in row
                    if isinstance(c.value, str) and c.value.startswith("=")]
        self.assertGreater(len(formulas), 1000)  # the calculation inside the file stays live
        self.assertEqual([f for f in formulas if model.search(f)], [])
        self.assertEqual([f for f in formulas if "[" in f], [])  # and does not go to other workbooks
        with zipfile.ZipFile(mz_path) as z:
            self.assertEqual([n for n in z.namelist() if "externalLink" in n], [])

    def test_balance_keeps_the_layout_of_the_source(self):
        """«Баланс» is the sheet of the source file as it is: the rows 6–60 and the columns D–H in their places, the styles, the
        merged cells and the page setup untouched (no fill of the builder, no new rows). D = the estimate of 2026, E–H = the plan
        of 2027; the money of УП «МИНГАЗ» covers the deficit of the operating flow, so the balance is zero at the end of a period."""
        from bp import cash
        bal, purch, cash_rows = self.registry["balance"], self.registry["purch"], self.registry["cash_rows"]
        src, wb = load_workbook(SRC)["Баланс"], load_workbook(self.build)["Баланс"]
        self.assertEqual((wb["D5"].value, wb["E5"].value), (2026, 2027))
        self.assertEqual(wb["B2"].value, "Баланс расходов и доходов на 2027 год")
        self.assertEqual([wb.cell(r, c).value for r in range(4, 61) for c in (1, 2, 3)],
                         [src.cell(r, c).value for r in range(4, 61) for c in (1, 2, 3)])  # the numbers, the names and the units
        self.assertEqual((wb.max_row, wb.max_column), (src.max_row, src.max_column))
        self.assertEqual({str(x) for x in wb.merged_cells.ranges}, {str(x) for x in src.merged_cells.ranges})
        self.assertEqual((wb.page_setup.orientation, wb.print_area), (src.page_setup.orientation, src.print_area))
        look = lambda ws: [[repr(getattr(ws.cell(r, c), attr)) for attr in ("font", "fill", "border", "alignment", "number_format")]
                           for r in range(1, src.max_row + 1) for c in range(1, 14)]
        self.assertEqual(look(wb), look(src))
        self.assertEqual((bal["income"], bal["crops"], bal["liv"], bal["mingaz_in"], bal["subsidy"], bal["expense"],
                          bal["mingaz_out"], bal["net"], bal["feed"], bal["other"]), (6, 7, 27, 34, 35, 39, 58, 59, 41, 57))
        m, p, z26 = q(cash.CASH_M), q(cash.PURCH), q(cash.CASH_26)
        self.assertEqual(wb["E59"].value, "=E6-E39")
        self.assertEqual(wb["E39"].value, "=SUM(E40:E58)")
        self.assertTrue(wb["E34"].value.startswith(f"=MAX(0,-MIN({m}!"))  # the deepest deficit of the months of the year
        self.assertEqual(wb["E58"].value, f"=E34-MAX(0,-{m}!U{cash_rows['net_c']})")  # the return: what is not needed at the end
        self.assertEqual(wb["E41"].value, f"={p}!G{purch['articles']['feed']}/1000")  # the feed: the items of the purchases plan
        cmp = q(cash.ZAK_CMP)
        # the purchases of 2026: the approved plan by service (in roubles); an article keeps its share inside its service of
        # the budget of 2026 (in thousands)
        self.assertEqual(wb["D41"].value, f"={z26}!D55*({cmp}!B5)/1000/({z26}!D55+{z26}!D63+{z26}!D64)")
        self.assertTrue(wb["D57"].value.startswith(f"={z26}!D71*({cmp}!B6+{cmp}!B9+{cmp}!B10+{cmp}!B11+{cmp}!B13)/1000/({z26}!D65+{z26}!D66+{z26}!D71)"
                                                   f"+{cmp}!B12/1000+"))  # «прочие»: the purchases, the canteen, the estimate consumption
        self.assertEqual(wb["D40"].value, f"={m}!C{cash_rows['payroll']}")  # the payroll of 2026: the line of the monthly budget
        self.assertEqual(wb["E40"].value, f"={m}!X{cash_rows['payroll']}")
        self.assertEqual(wb["E29"].value, f"={q(cash.REV75)}!U19")  # the milk: 7.5
        self.assertEqual(wb["F46"].value, f"={m}!F{cash_rows['fuel']}")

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
        self.assertIn(f"{q(cash.ZAK_CMP)}!B5", ws[f"C{rows['p_zoo']}"].value)  # 2026: the approved plan of purchases by service
        self.assertEqual(ws[f"C{rows['purch']}"].value, "=" + "+".join(f"C{rows['p_' + k]}" for k in cash.OPERATING))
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
        self.assertEqual(len(self.registry["ext_frozen"]), 46)  # the hidden legacy sheet «ВП 2025 -» does not need the file of 2025
        self.assertGreaterEqual(len(self.registry["links_dropped"]), 1)  # the links no formula uses any more are forgotten
        self.assertEqual(len(self.registry["links_left"]), 1)  # one link stays: the approved sheets МОЛОКО 19 and ЗАГОТОВКА КОРМОВ
        self.assertTrue(all("2025" not in t for t in self.registry["links_left"]))

    def test_inject_cache_keeps_formulas_and_adds_values(self):
        """inject_cache.py writes the values of the recalculation into the built file: the formulas and the package stay."""
        import zipfile
        recalc, final = TMP / "build_recalc.xlsx", TMP / "build_final.xlsx"
        if not recalc.exists():
            self.skipTest("the recalculation is made by test_control_figures_after_recalculation")
        res = subprocess.run([PY, "-I", str(ROOT / "scripts" / "inject_cache.py"), str(self.build), str(recalc), str(final)],
                             capture_output=True, text=True, encoding="utf-8", errors="replace")
        self.assertEqual(res.returncode, 0, (res.stdout + res.stderr)[-800:])
        formulas, values = load_workbook(final), load_workbook(final, data_only=True)
        self.assertTrue(str(formulas["ВЫРУЧКА ТОВАРН 7.5"]["U29"].value).startswith("="))
        self.assertAlmostEqual(values["ВЫРУЧКА ТОВАРН 7.5"]["U29"].value, 17775.0268, delta=0.001)
        self.assertAlmostEqual(values["ТАБЛИЦА 13"]["E76"].value, 304, delta=0.001)
        self.assertEqual(values["ОСНОВНЫЕ ПОКАЗАТЕЛИ 6.8"]["J20"].value, "х")
        with zipfile.ZipFile(self.build) as before, zipfile.ZipFile(final) as after:
            self.assertEqual([i.filename for i in before.infolist()], [i.filename for i in after.infolist()])
            self.assertIn(b'fullCalcOnLoad="1"', after.read("xl/workbook.xml"))
        report = TMP / "verify_final.txt"
        res = subprocess.run([PY, "-I", str(ROOT / "scripts" / "bp" / "verify.py"), str(final), str(self.build.with_suffix(".registry.json")),
                              str(report)], capture_output=True, text=True, encoding="utf-8", errors="replace")
        self.assertEqual(res.returncode, 0, report.read_text(encoding="utf-8")[-1500:])

    def test_justification_sheet_registry_and_growth_columns(self):
        """ОБОСНОВАНИЕ ТЕМПОВ follows 6.8; the registry points at justified rows with live texts; ПРИБЫЛЬ 54 / ТРУД 37 have
        the growth column; the rates of ДБ-ст are the rates of ПРИБЫЛЬ 54."""
        from bp import justify, labor, misc
        just, forms = self.registry["just"], self.registry["forms"]
        wb = load_workbook(self.build)
        ws = wb[justify.JUST]
        self.assertEqual((ws.sheet_state, wb.sheetnames.index(justify.JUST)), ("visible", wb.sheetnames.index(summary.S68) + 1))
        self.assertGreater(len(just["registry"]), 150)
        for entry in just["registry"]:
            self.assertIn(entry["key"], just["rows"])
            self.assertTrue(entry["cells"], entry["key"])
        texts = [c for column in ("J", "B") for row in ws[f"{column}5:{column}500"] for c in row
                 if isinstance(c.value, str) and c.value.startswith("=") and "TEXT(" in c.value]
        self.assertGreater(len(texts), 100)  # the texts with live numbers (the rest of the texts has no placeholders)
        registry_items = self.registry["just"]["blocks"][-1]["items"]
        self.assertTrue(all(ws[f"J{it['row']}"].value == f"=J{self.registry['just']['registry'][i]['row']}"
                            for i, it in enumerate(registry_items)))  # the registry repeats the text of the justified row
        self.assertIn("IF(OR(NOT(ISNUMBER(D", ws[f"F{just['rows']['revenue']}"].value)
        self.assertIn(q(summary.S68), ws[f"D{just['rows']['revenue']}"].value)
        self.assertEqual(len(justify.KNOWN), 2)  # the programme sheets follow the form now: two defects of formulas remain
        self.assertIn(justify._ranges([8, 9, 10, 25, 26]), "8–10, 25–26")
        self.assertEqual((wb["ПРИБЫЛЬ 54"]["I4"].value, wb["ТРУД 37"]["I5"].value), ("2027 к 2026, %", "2027 к 2026, %"))
        self.assertTrue(wb["ПРИБЫЛЬ 54"]["I6"].value.startswith("=IF(OR(N("))
        dbst = wb[misc.DBST]
        self.assertEqual(dbst[f"C{forms['dbst']['ros_sales']}"].value, f"=ROUND({ref(labor.P54, 'D11')}/{ref(labor.P54, 'D6')}*100,1)")
        self.assertEqual(dbst[f"C{forms['dbst']['vp']}"].value, f"={q(misc.T13)}!D45")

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
        # the content of the Word document: the same wording with Russian numbers
        doc_json = TMP / "doc_content.json"
        res = subprocess.run([PY, "-I", str(ROOT / "scripts" / "doc_content.py"), str(recalc), str(self.build.with_suffix(".registry.json")),
                              str(doc_json)], capture_output=True, text=True, encoding="utf-8", errors="replace")
        self.assertEqual(res.returncode, 0, res.stdout + res.stderr)
        doc = json.loads(doc_json.read_text(encoding="utf-8"))
        self.assertEqual(len(doc["sections"]), 11)
        self.assertGreater(len(doc["appendix"]["rows"]), 150)
        self.assertEqual(len(doc["appendix"]["rows"][0]["cells"]), 9)
        tables = [p["table"] for s in doc["sections"] for p in s["parts"] if "table" in p]
        texts = [row["cells"][-1] for t in tables if len(t["cols"]) == 7 for row in t["rows"]]
        self.assertGreater(len(texts), 200)
        self.assertTrue(all(t and "None" not in t and "#VALUE" not in t for t in texts))
        self.assertTrue(texts[0].startswith("Прирост +1\u00a0388,0 тыс. руб. (+8,5 %): молоко +1\u00a0339,4"), texts[0])
        self.assertTrue(all(len(t["cols"]) == 6 for t in tables if len(t["cols"]) != 7))  # the section explained by a paragraph
        self.assertEqual(len(doc["notes"]["items"]), 2)  # the programme sheets follow the form now: two defects of formulas remain
        # the main workbook after the split: the sheets of the source, the values equal to the recalculated model
        main_raw, main_recalc = TMP / "main_raw.xlsx", TMP / "main_recalc.xlsx"
        res = subprocess.run([PY, "-I", str(ROOT / "scripts" / "split_workbook.py"), str(self.build), str(recalc), str(SRC),
                              str(main_raw), str(TMP / "calc_raw.xlsx")], capture_output=True)
        self.assertEqual(res.returncode, 0, res.stderr.decode("utf-8", "replace")[-1500:])
        subprocess.run([PY, "-I", str(ROOT / "scripts" / "recalc.py"), str(main_raw), str(main_recalc)], check=True, capture_output=True)
        report = TMP / "check_split.txt"
        res = subprocess.run([PY, "-I", str(ROOT / "scripts" / "check_split.py"), str(main_recalc), str(self.build), str(recalc), str(SRC),
                              str(report)], capture_output=True)
        self.assertEqual(res.returncode, 0, report.read_text(encoding="utf-8")[-2500:] + res.stderr.decode("utf-8", "replace")[-1500:])

    def test_text_document_follows_the_model(self):
        """The Word text of the business plan: sections 2–6 are written in after the headings of the customer, the numbering
        follows the table of contents, the figures are those of the model, every table is as wide as the text and repeats its
        header on the next page."""
        import bp_text
        from docx import Document
        from docx.oxml.ns import qn
        docx_in = ROOT / "inputs" / "v3" / "bp2027_text_v3.docx"
        recalc = TMP / "build_recalc.xlsx"
        if not docx_in.exists():
            self.skipTest("the text of the customer is not available")
        if not recalc.exists():
            self.skipTest("the recalculation is made by test_control_figures_after_recalculation")
        out = TMP / "plan_text.docx"
        res = subprocess.run([PY, "-I", str(ROOT / "scripts" / "bp_text.py"), str(docx_in), str(recalc), str(out)], capture_output=True)
        self.assertEqual(res.returncode, 0, (res.stdout + res.stderr).decode("utf-8", "replace")[-1500:])
        doc = Document(out)
        texts = [p.text.strip() for p in doc.paragraphs]
        body = texts[len(texts) - 1 - texts[::-1].index(bp_text.T.CH2):]  # from the chapter 2 of the body, not of the contents
        self.assertEqual(texts.count(bp_text.T.CH2), 2)  # the table of contents and the body
        self.assertEqual(texts.count(bp_text.T.CH4), 2)  # the new chapter stands in the body too
        self.assertNotIn(bp_text.OLD_CH5, texts)
        self.assertFalse([t for t in texts if t.startswith("4.") and t != bp_text.T.CH4])  # the finances are section 5
        self.assertEqual(texts.count(bp_text.T.H56), 2)  # «5.6 Финансовый план…»: the contents and the renumbered heading
        self.assertFalse([t for t in body if not t])  # no empty paragraph holds the place of a section any more
        chapters = [next(p for p in reversed(doc.paragraphs) if p.text.strip() == key) for key in bp_text.CHAPTERS]
        self.assertTrue(all(p.paragraph_format.page_break_before for p in chapters))
        heading31 = next(p for p in reversed(doc.paragraphs) if p.text.strip() == bp_text.T.H31)  # in the body, not the contents
        self.assertTrue(heading31.paragraph_format.keep_with_next)  # a heading does not stay alone at the foot of a page
        self.assertEqual(len(doc.tables), 34)  # five of the customer and twenty-nine of the text
        for table in doc.tables[5:]:
            rows = table._tbl.findall(qn("w:tr"))
            self.assertIsNotNone(rows[0].find(qn("w:trPr") + "/" + qn("w:tblHeader")), "the header repeats on the next page")
            self.assertTrue(all(row.find(qn("w:trPr") + "/" + qn("w:cantSplit")) is not None for row in rows))
            self.assertEqual(sum(int(col.get(qn("w:w"))) for col in table._tbl.tblGrid), bp_text.TEXT_WIDTH)
        joined = "\n".join(texts) + "\n".join(c.text for t in doc.tables[5:] for row in t.rows for c in row.cells)
        for figure in ("3\u00a0973,8", "17\u00a0775,0", "23\u00a0094,1", "1\u00a0553,75", "109,8", "9\u00a0371"):
            self.assertIn(figure, joined)
        self.assertNotIn("None", joined)  # a missing figure would show as the word None
        self.assertNotIn("{", joined)  # an unsubstituted placeholder of the text
        # the labour paragraph: the revised headcount (against the form of 08.12.2026), its start from January, the revenue per a worker
        from bp import justify
        from bp.plan_text import fmt_ru as ru
        labour = next(t for t in body if t.startswith("Труд и заработная плата."))
        self.assertIn(f"— {ru(sources.HC_TOTAL_2027, '#,##0')} человек, прирост "
                      f"{ru(sources.HC_TOTAL_2027 - sources.fact_value('hc'), '#,##0')} человек (", labour)
        self.assertIn(f"с января — {ru(sources.HC_2027[0], '0.0')} человека", labour)
        self.assertIn(f"({ru(round(sources.rev_emp_rate(sources.HC_TOTAL_2027), 1), '0.0')} %): темп не ниже уровня 2026 года", labour)
        self.assertTrue(justify.HC_CUT > 0 and justify.K_REV < 1 < justify.K_VA)  # the wording of the justification follows it
        written = "\n".join(body) + "\n".join(c.text for t in doc.tables[5:] for row in t.rows for c in row.cells).lower()
        for word in ("калькулятор", "утверждённ", "утвержженн", "презентац", "техническ"):  # the plan is not "calculated by" side files
            self.assertNotIn(word, written, word)

    def test_word_document_renders(self):
        """render.js (docx-js) builds the document from the content JSON; the skill's postcheck accepts it."""
        import shutil
        import zipfile
        node = shutil.which("node")
        if not node or not (ROOT / "scripts" / "docx" / "node_modules" / "docx").exists():
            self.skipTest("node or the docx package is not installed")
        doc_json = TMP / "doc_content.json"
        if not doc_json.exists():
            self.skipTest("the content JSON is built by test_control_figures_after_recalculation")
        out = TMP / "justification.docx"
        res = subprocess.run([node, str(ROOT / "scripts" / "docx" / "render.js"), str(doc_json), str(out)], capture_output=True, text=True,
                             encoding="utf-8", errors="replace")
        self.assertEqual(res.returncode, 0, res.stderr)
        with zipfile.ZipFile(out) as z:
            xml = z.read("word/document.xml").decode("utf-8")
            self.assertIn("Обоснование темпов роста", xml)
            self.assertIn('w:orient="landscape"', xml)
            self.assertEqual(xml.count("w:tblHeader"), xml.count("<w:tbl>") - 1)  # every table but the signatures repeats its header
        postcheck = Path.home() / ".zcode/cli/plugins/cache/zcode-plugins-official/documents/0.2.10/skills/docx/scripts/postcheck.py"
        if postcheck.exists():
            res = subprocess.run([PY, str(postcheck), str(out)], capture_output=True, text=True, encoding="utf-8")
            self.assertEqual(res.returncode, 0, (res.stdout + res.stderr)[-800:])

    def test_word_speech_fits_two_pages(self):
        """The speech for the defence (bp/speech.py): every figure is read from the recalculated model and keeps its unit
        on the same line, no broken template, no word about side files; set in Word by speech.js it takes two pages at
        most (LibreOffice lays it out); the skill's postcheck accepts the document."""
        import shutil
        import zipfile
        import recalc
        from bp.speech import CLOSE, LIMIT_WORDS, OPEN, speech
        recalc_xlsx = TMP / "build_recalc.xlsx"
        if not recalc_xlsx.exists():
            self.skipTest("the recalculation is made by test_control_figures_after_recalculation")
        doc = speech(load_workbook(recalc_xlsx, data_only=True))
        parts = [part for block in doc["blocks"] for part in block["parts"]]
        self.assertLessEqual(doc["words"], LIMIT_WORDS)
        self.assertEqual([p.count(OPEN) for p in parts], [p.count(CLOSE) for p in parts])
        joined = " ".join(parts)
        unmarked = joined.replace(OPEN, "").replace(CLOSE, "")  # the marks cut a figure from its unit in the source text
        plain = unmarked.replace("\u00a0", " ")
        for broken in ("{", "}", "None", "nan", "..", "тыс. руб. тыс. руб."):
            self.assertNotIn(broken, plain, broken)
        for figure in ("17\u00a0775,0\u00a0тыс.\u00a0руб.", "9\u00a0371\u00a0т", "7\u00a0854\u00a0кг", "304\u00a0тыс.\u00a0руб."):
            self.assertIn(figure, unmarked, figure)  # the figures of form 6.8: a figure and its unit are not split
        for word in ("калькулятор", "утверждённ", "утвержженн", "презентац", "техническ"):
            self.assertNotIn(word, plain.lower(), word)
        # the headcount of the plan and its difference from the form of 08.12.2026 are said with the figures of the model
        from bp import justify
        from bp.plan_text import INT, men, n, pc
        ws68 = load_workbook(recalc_xlsx, data_only=True)[summary.S68]
        hc27, rp26, rp27 = ws68["E51"].value, ws68["D53"].value, ws68["E53"].value
        said = lambda prefix: "".join(p for b in doc["blocks"] if b["h"].startswith(prefix) for p in b["parts"])  # noqa: E731
        self.assertIn(f"Численность — {n(hc27, INT)} {men(hc27)},", said("5."))
        if justify.HC_CUT > 0:  # the headcount is revised: the speech asks to accept the form with this change
            self.assertIn(f"численность — {n(hc27, INT)} вместо {n(justify.HC_FORM_2027, INT)} (форма «ТЭП (2)»",
                          said("7."))
            self.assertIn(f"({pc(rp26, rp27)}\u00a0%)", said("5."))
        node = shutil.which("node")
        pdfinfo = Path.home() / ".zcode" / "preinstalled-tools" / "production" / "bin" / "pdfinfo.exe"
        if not node or not (ROOT / "scripts" / "docx" / "node_modules" / "docx").exists():
            self.skipTest("node or the docx package is not installed")
        if not recalc.LAUNCHER.exists() or not pdfinfo.exists():
            self.skipTest("LibreOffice or pdfinfo is not installed")
        content, out = TMP / "speech_content.json", TMP / "speech.docx"
        res = subprocess.run([PY, "-I", str(ROOT / "scripts" / "speech_doc.py"), str(recalc_xlsx), str(content)], capture_output=True)
        self.assertEqual(res.returncode, 0, (res.stdout + res.stderr).decode("utf-8", "replace")[-800:])
        res = subprocess.run([node, str(ROOT / "scripts" / "docx" / "speech.js"), str(content), str(out)], capture_output=True)
        self.assertEqual(res.returncode, 0, res.stderr)
        with zipfile.ZipFile(out) as z:
            xml = z.read("word/document.xml").decode("utf-8")
        self.assertNotIn(OPEN, xml)  # the marks are gone; in bold: every marked figure, every heading, the title
        self.assertEqual(xml.count("<w:b/>"), sum(p.count(OPEN) for p in parts) + len(doc["blocks"]) + 1)
        self.assertNotIn('w:orient="landscape"', xml)
        pdf = TMP / "speech_pdf"
        pdf.mkdir(exist_ok=True)
        for old in pdf.glob("speech.pdf"):
            old.unlink()
        res = subprocess.run([PY, "-X", "utf8", str(recalc.LAUNCHER), "run", "--", "--convert-to", "pdf", "--outdir", str(pdf),
                              str(out)], capture_output=True, timeout=300)
        info = subprocess.run([str(pdfinfo), str(pdf / "speech.pdf")], capture_output=True)
        pages = re.search(rb"Pages:\s+(\d+)", info.stdout)
        self.assertIsNotNone(pages, ((res.stdout + res.stderr).decode("utf-8", "replace") + info.stdout.decode("utf-8", "replace"))[-800:])
        self.assertLessEqual(int(pages.group(1)), 2, "the speech is written for two pages")
        postcheck = Path.home() / ".zcode/cli/plugins/cache/zcode-plugins-official/documents/0.2.10/skills/docx/scripts/postcheck.py"
        if postcheck.exists():
            res = subprocess.run([PY, str(postcheck), str(out)], capture_output=True, text=True, encoding="utf-8")
            self.assertEqual(res.returncode, 0, (res.stdout + res.stderr)[-800:])


if __name__ == "__main__":
    unittest.main()
