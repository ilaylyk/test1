"""Tests of the rules of the planner as they are given on the command line (synthetic figures)."""
import sys
import unittest
from decimal import Decimal as D
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "scripts"))
from tep_calc import model as m  # noqa: E402
from tep_calc.rules import Rules, parse_by_product, ru  # noqa: E402


def year():
    """A year of two months: milk 10 t at 100 (110 with VAT), meat 5 t in each month at 2000 (2200), the others zero."""
    z, t = [D(0), D(0)], [D(10), D(0)]
    prods = {"milk": m.Product(t, [D(100)] * 2, [D(110)] * 2, [D(60)] * 2), "meat": m.Product([D(5)] * 2, [D(2000)] * 2, [D(2200)] * 2, [D(2500)] * 2)}
    prods.update({n: m.Product(z, [D(300)] * 2, [D(330)] * 2, [D(200)] * 2) for n in ("rape", "grain")})
    return m.Inputs(prods, D("3.6"), [D(100), D(0)], [D(110), D(0)], [D(50), D(0)])


class ParseTests(unittest.TestCase):
    def test_by_product(self):
        self.assertEqual(parse_by_product("milk=10, meat=1.025"), {"milk": D("10"), "meat": D("1.025")})
        self.assertEqual(parse_by_product(None), {})
        self.assertEqual(parse_by_product(""), {})

    def test_an_unknown_product_is_refused(self):
        with self.assertRaises(SystemExit):
            parse_by_product("water=10")
        with self.assertRaises(SystemExit):
            parse_by_product("milk")

    def test_russian_figures(self):
        self.assertEqual(ru(D("18328.46"), "0.1"), "18\u00a0328,5")
        self.assertEqual(ru(D("18328.46")), "18\u00a0328")  # a whole number by default
        self.assertEqual(ru(D("4321"), "1"), "4\u00a0321")
        self.assertEqual(ru(12345.625, "0.01"), "12\u00a0345,63")


class RulesTests(unittest.TestCase):
    def setUp(self):
        self.base = year()
        self.totals = m.compute(self.base)

    def test_without_rules_the_years_keep_2027(self):
        rules = Rules.parse(None, None, None)
        self.assertEqual(rules.economies(self.base, self.totals, (2028,)), {})
        self.assertEqual(rules.notes({}), ["Цены и себестоимость 2028-2030 — на уровне 2027 года, без индексации."])

    def test_a_kopeck_a_kilogram_is_ten_rubles_a_tonne(self):
        rules = Rules.parse("milk=10", None, None)
        economies = rules.economies(self.base, self.totals, (2028, 2029))
        self.assertEqual([economies[y].price["milk"] for y in (2028, 2029)], [D("110.00"), D("120.00")])
        self.assertEqual(economies[2029].unit["meat"], D("2500.00"))  # no cost rule: the unit cost of the base
        self.assertIn("2028 — 110,00 → 2029 — 120,00 руб./т", rules.notes(economies)[0])
        self.assertIn("Цена молока без НДС: +10,00 руб./т в год (+1,00 коп./кг)", rules.notes(economies)[0])
        self.assertIn("Цены мяса, рапса, зерновых — на уровне 2027 года", rules.notes(economies)[1])

    def test_the_costs_take_the_multiplier_and_so_does_the_cost_of_the_others(self):
        rules = Rules.parse(None, "meat=1.025", "1.03")
        economies = rules.economies(self.base, self.totals, (2028, 2029))
        self.assertEqual([economies[y].unit["meat"] for y in (2028, 2029)], [D("2575.00"), D("2652.25")])
        self.assertEqual([economies[y].other_cost_index for y in (2028, 2029)], [D("1.03"), D("1.0609")])
        self.assertEqual(economies[2029].price["meat"], D("2101.25"))
        note = rules.notes(economies)[-1]
        self.assertIn("×1,030", note)
        self.assertIn("3,0 % в год", note)
        planned = m.plan_year(self.base, self.totals, m.Targets(D(10), D(10), D(0), D(0)), economies[2028])
        self.assertEqual(planned.other_cost, [D("51.50"), D(0)])
        self.assertEqual(planned.other_rev, [D(100), D(0)])  # «ПРОЧИЕ»: only the cost is indexed


if __name__ == "__main__":
    unittest.main()
