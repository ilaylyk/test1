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
import split_workbook  # noqa: E402

SRC = ROOT / "inputs" / "bp2027.xlsx"
CALC = ROOT / "inputs" / "calc.xlsx"
EXAMPLE = ROOT / "inputs" / "dop" / "mz_analiz.xlsx"  # the example of the customer: the material costs by article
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
        """The average headcount of 2027 is the figure of the customer (172): the monthly path is the shape of the presentation of
        02.12.2026 (181,7 on the average) scaled to it; the quarterly averages are the means of the months."""
        self.assertEqual(sources.HC_TOTAL_2027, 172)
        self.assertAlmostEqual(sum(sources.HC_2027) / 12, 172, delta=0.001)
        for qi, expected in enumerate(sources.HC_Q_CUM):
            months = sources.HC_2027[: 3 * (qi + 1)]
            self.assertEqual(round(sum(months) / len(months), 1), expected)
        scale = 172 * 12 / sum(sources.HC_PATH)
        for month, presentation in zip(sources.HC_2027[:-1], sources.HC_PATH[:-1]):  # the last month takes the rounding residue
            self.assertAlmostEqual(month / presentation, scale, delta=0.001)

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
                         "Численность +11,7 % при выручке 17\u00a0332,1 тыс. руб. (+5,8 %).")
        self.assertEqual(justify.render_text("{revenue@0} → {revenue} ({revenueΔ})", value), "16\u00a0387,0 → 17\u00a0332,1 (+945,1)")
        self.assertEqual(justify.render_text("{hc#} % к средней", value), "111,7 % к средней")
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


@unittest.skipUnless(SRC.exists() and CALC.exists(), "source files are not available")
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
                             capture_output=True, text=True)
        self.assertEqual(res.returncode, 0, (res.stdout + res.stderr)[-800:])
        formulas, values = load_workbook(final), load_workbook(final, data_only=True)
        self.assertTrue(str(formulas["ВЫРУЧКА ТОВАРН 7.5"]["U29"].value).startswith("="))
        self.assertAlmostEqual(values["ВЫРУЧКА ТОВАРН 7.5"]["U29"].value, 17332.1272, delta=0.001)
        self.assertAlmostEqual(values["ТАБЛИЦА 13"]["E76"].value, 342, delta=0.001)
        self.assertEqual(values["ОСНОВНЫЕ ПОКАЗАТЕЛИ 6.8"]["J20"].value, "х")
        with zipfile.ZipFile(self.build) as before, zipfile.ZipFile(final) as after:
            self.assertEqual([i.filename for i in before.infolist()], [i.filename for i in after.infolist()])
            self.assertIn(b'fullCalcOnLoad="1"', after.read("xl/workbook.xml"))
        report = TMP / "verify_final.txt"
        res = subprocess.run([PY, "-I", str(ROOT / "scripts" / "bp" / "verify.py"), str(final), str(self.build.with_suffix(".registry.json")),
                              str(report)], capture_output=True, text=True)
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
        self.assertIn("709", justify.KNOWN[(justify.S20, 7)])  # the stale estimate of the approved sheet: reported, not corrected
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
                              str(doc_json)], capture_output=True, text=True)
        self.assertEqual(res.returncode, 0, res.stdout + res.stderr)
        doc = json.loads(doc_json.read_text(encoding="utf-8"))
        self.assertEqual(len(doc["sections"]), 11)
        self.assertGreater(len(doc["appendix"]["rows"]), 150)
        self.assertEqual(len(doc["appendix"]["rows"][0]["cells"]), 9)
        tables = [p["table"] for s in doc["sections"] for p in s["parts"] if "table" in p]
        texts = [row["cells"][-1] for t in tables if len(t["cols"]) == 7 for row in t["rows"]]
        self.assertGreater(len(texts), 200)
        self.assertTrue(all(t and "None" not in t and "#VALUE" not in t for t in texts))
        self.assertTrue(texts[0].startswith("Прирост +945,1 тыс. руб. (+5,8 %): молоко +896,5"), texts[0])
        self.assertTrue(all(len(t["cols"]) == 6 for t in tables if len(t["cols"]) != 7))  # the section explained by a paragraph
        self.assertEqual(len(doc["notes"]["items"]), 4)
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
        for figure in ("3\u00a0973,8", "17\u00a0332,1", "1\u00a0553,75", "109,8", "4\u00a0768,3"):
            self.assertIn(figure, joined)
        self.assertNotIn("None", joined)  # a missing figure would show as the word None
        self.assertNotIn("{", joined)  # an unsubstituted placeholder of the text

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
        res = subprocess.run([node, str(ROOT / "scripts" / "docx" / "render.js"), str(doc_json), str(out)], capture_output=True, text=True)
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


if __name__ == "__main__":
    unittest.main()
