"""Tests of the model on synthetic figures (no customer data here): the arithmetic of the calculator, the spread of the
annual tonnes over the months, the indices, the rounding of the form. The reproduction of the real calculator of 2027 and
the reading of the form are tested against the input workbooks when they are in `in/`."""
import sys
import unittest
from decimal import Decimal as D
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "scripts"))
from tep_calc import model as m  # noqa: E402

CALC, FORM = ROOT / "in" / "calc" / "calc.xlsx", ROOT / "in" / "form" / "form.xlsx"


def inputs(fat="3.6", milk=(10, 100, 110, 60), meat=(5, 2000, 2200, 2500), rape=(2, 300, 330, 200), grain=(4, 400, 440, 350),
           other=(100, 110, 50)):
    """A year of two months from (tonnes, price, price with VAT, unit cost) per product: everything is sold in January,
    the meat in both months; «ПРОЧИЕ» = (revenue, revenue with VAT, cost) of January."""
    def product(spec, tonnes):
        _, price, vat, cost = (D(str(v)) for v in spec)
        return m.Product(tonnes, [price] * len(tonnes), [vat] * len(tonnes), [cost] * len(tonnes))

    prods = {"milk": product(milk, [D(milk[0]), D(0)]), "meat": product(meat, [D(meat[0])] * 2),
             "rape": product(rape, [D(rape[0]), D(0)]), "grain": product(grain, [D(grain[0]), D(0)])}
    return m.Inputs(prods, D(fat), [D(other[0]), D(0)], [D(other[1]), D(0)], [D(other[2]), D(0)])


class RoundingTests(unittest.TestCase):
    def test_half_goes_away_from_zero(self):  # Excel ROUND, not the banker's rounding of Python
        self.assertEqual(m.q(D("2.5"), "1"), D("3"))
        self.assertEqual(m.q(D("-2.5"), "1"), D("-3"))
        self.assertEqual(m.q(D("60.25"), "0.1"), D("60.3"))
        self.assertEqual(m.q(D("2.375"), "0.01"), D("2.38"))

    def test_whole_numbers_go_to_the_cells_as_integers(self):
        self.assertIs(type(m.number(D("715.000"))), int)
        self.assertEqual(m.number(D("60.2")), 60.2)

    def test_price_with_vat_to_a_kopeck(self):
        self.assertEqual(m.vat_price(D("100.125")), D("110.14"))
        self.assertEqual(m.vat_price(D("100")), D("110.00"))

    def test_a_float_cell_becomes_a_decimal_through_its_str(self):
        self.assertEqual(m.dec(60.2), D("60.2"))
        self.assertEqual(m.dec(1234.5), D("1234.5"))
        self.assertEqual(m.dec(4321), D(4321))
        with self.assertRaises(TypeError):
            m.dec("715")


class SpreadTests(unittest.TestCase):
    def test_the_total_and_the_proportions_are_kept(self):
        self.assertEqual(m.spread([D(1), D(1), D(2)], D(8), "1"), [D(2), D(2), D(4)])

    def test_the_empty_months_stay_empty_and_the_last_sale_takes_the_rest(self):
        # rapeseed is sold in July-September only: the rest of the rounding belongs to September, not to December
        base = [D(0)] * 6 + [D(6), D(4), D(2)] + [D(0)] * 3
        months = m.spread(base, D(13), "1")
        self.assertEqual(sum(months), D(13))
        self.assertEqual(months[:6], [D(0)] * 6)
        self.assertEqual(months[9:], [D(0)] * 3)
        self.assertEqual(months[6:9], [D(7), D(4), D(2)])  # 6.5 rounds up, 4.33 down, the last sale takes the rest

    def test_decimal_places(self):
        self.assertEqual(m.spread([D(1), D(2)], D(1), "0.1"), [D("0.3"), D("0.7")])

    def test_a_year_without_a_base_is_refused(self):
        self.assertEqual(m.spread([D(0), D(0)], D(0), "1"), [D(0), D(0)])  # nothing to sell: nothing to spread
        with self.assertRaises(ValueError):
            m.spread([D(0), D(0)], D(5), "1")
        with self.assertRaises(ValueError):
            m.spread([D(-1), D(2)], D(5), "1")


class ComputeTests(unittest.TestCase):
    def test_the_formulas_of_the_calculator(self):
        t = m.compute(inputs())
        self.assertEqual((t.tonnes["milk"], t.rev["milk"], t.rev_vat["milk"], t.cost["milk"]), (D(10), D(1000), D(1100), D(600)))
        self.assertEqual((t.tonnes["meat"], t.rev["meat"], t.rev_vat["meat"], t.cost["meat"]), (D(10), D(20000), D(22000), D(25000)))
        self.assertEqual((t.tonnes["rape"], t.rev["rape"]), (D(2), D(600)))
        self.assertEqual((t.tonnes["grain"], t.rev["grain"]), (D(4), D(1600)))
        self.assertEqual((t.rev_total, t.rev_vat_total, t.cost_total), (D(23300), D(25630), D(27450)))
        self.assertEqual((t.profit_livestock, t.profit_plant, t.profit_other, t.profit_total), (D(-4600), D(400), D(50), D(-4150)))
        self.assertEqual(t.profitability, D(-4150) / D(27450))
        self.assertEqual(t.sales_profitability, D(-4150) / D(25630))

    def test_milk_is_paid_in_the_credited_weight(self):
        t = m.compute(inputs(fat="3.9"))
        self.assertEqual(t.tonnes["milk"], D(10))
        self.assertEqual(t.paid["milk"], D(10) * D("3.9") / D("3.6"))
        self.assertEqual(t.cost["milk"], t.paid["milk"] * 60)
        self.assertEqual(t.rev["milk"], t.paid["milk"] * 100)

    def test_the_annual_cells_follow_the_layout_of_the_sheets(self):
        cells = m.annual_cells(m.compute(inputs()), 2029)
        rev, cost, profit = "ВЫРУЧКА 2029", "СЕБЕСТОИМОСТЬ 2029", "ПРИБЫЛЬ ОТ РЕАЛИЗАЦИИ 2029"
        self.assertEqual(cells[rev, "Y5"], D(10))  # the milk tonnes, the credited weight under them
        self.assertEqual(cells[rev, "Y6"], D(10))
        self.assertEqual(cells[rev, "Y9"], D(1000))  # the milk revenue
        self.assertEqual(cells[rev, "Y11"], D(10))  # the meat tonnes: no credited row in this block
        self.assertEqual(cells[rev, "Y14"], D(20000))
        self.assertEqual(cells[rev, "Y19"], D(600))  # rapeseed
        self.assertEqual(cells[rev, "Y24"], D(1600))  # grain
        self.assertEqual((cells[rev, "Y28"], cells[rev, "Y29"]), (D(23300), D(25630)))
        self.assertEqual((cells[cost, "Y8"], cells[cost, "Y11"], cells[cost, "Y19"]), (D(600), D(25000), D(27450)))
        self.assertEqual((cells[profit, "Y8"], cells[profit, "Y13"]), (D(400), D(-5000)))
        self.assertEqual((cells[profit, "Y18"], cells[profit, "Y33"], cells[profit, "Y38"]), (D(-4600), D(400), D(50)))
        self.assertEqual((cells[profit, "Y43"], cells[profit, "Y41"]), (D(-4150), D(2330)))  # the profit, the VAT
        self.assertEqual(cells[profit, "Y58"], D(-4150))  # «КОНТРОЛЬ»


class PlanYearTests(unittest.TestCase):
    def setUp(self):
        self.base = inputs(milk=(10, 100, 110, 60), meat=(5, 2000, 2200, 2500))
        self.base_totals = m.compute(self.base)

    def test_the_tonnes_of_the_form_are_spent_over_the_months_and_sum_up_to_them(self):
        targets = m.Targets(milk_t=D(25), meat_t=D("12.5"), rape_t=D(30), grain_t=D(0))
        planned = m.plan_year(self.base, self.base_totals, targets)
        for name in m.PRODUCTS:
            self.assertEqual(sum(planned.products[name].tonnes), getattr(targets, f"{name}_t"))
        self.assertEqual(planned.products["milk"].tonnes, [D(25), D(0)])  # January had all the milk of the base
        self.assertEqual(planned.products["meat"].tonnes, [D("6.3"), D("6.2")])

    def test_without_indexation_every_product_keeps_the_unit_margin_of_the_base(self):
        targets = m.Targets(milk_t=D(25), meat_t=D("12.5"), rape_t=D(30), grain_t=D(20))
        planned = m.plan_year(self.base, self.base_totals, targets)
        got = m.compute(planned)
        for name in m.PRODUCTS:
            self.assertEqual(got.rev[name] / got.paid[name], self.base_totals.rev[name] / self.base_totals.paid[name])
            self.assertEqual(got.cost[name] / got.paid[name], self.base_totals.cost[name] / self.base_totals.paid[name])
            self.assertEqual(planned.products[name].price, self.base.products[name].price)  # the typed prices are kept as they are
            self.assertEqual(planned.products[name].price_vat, self.base.products[name].price_vat)
        self.assertEqual((got.other_rev, got.other_cost), (self.base_totals.other_rev, self.base_totals.other_cost))

    def doubled(self):
        """The economy of the base year with every price and every unit cost doubled, «ПРОЧИЕ» cost included."""
        now = m.economy_of(self.base, self.base_totals)
        return m.Economy({n: v * 2 for n, v in now.price.items()}, {n: v * 2 for n, v in now.unit.items()}, D(2))

    def test_the_same_multiplier_on_prices_and_costs_scales_the_money_and_keeps_the_margins(self):
        targets = m.Targets(milk_t=D(25), meat_t=D("12.5"), rape_t=D(30), grain_t=D(20))
        got = m.compute(m.plan_year(self.base, self.base_totals, targets, self.doubled()))
        twice = m.compute(m.plan_year(self.base, self.base_totals, targets))
        for name in m.PRODUCTS:
            self.assertEqual(got.rev[name], twice.rev[name] * 2)
            self.assertEqual(got.rev_vat[name], twice.rev_vat[name] * 2)
            self.assertEqual(got.cost[name], twice.cost[name] * 2)
        self.assertEqual(got.profit("milk"), twice.profit("milk") * 2)
        self.assertEqual(got.profit("meat"), twice.profit("meat") * 2)
        self.assertEqual((got.other_rev, got.other_cost), (twice.other_rev, twice.other_cost * 2))  # «ПРОЧИЕ»: only the cost follows

    def test_the_prices_and_the_costs_may_move_apart(self):
        targets = m.Targets(milk_t=D(10), meat_t=D(10), rape_t=D(0), grain_t=D(0))
        now = m.economy_of(self.base, self.base_totals)
        dearer = m.Economy({n: m.q(v * D("1.1"), "0.01") for n, v in now.price.items()}, now.unit)
        planned = m.plan_year(self.base, self.base_totals, targets, dearer)
        got = m.compute(planned)
        self.assertEqual(got.rev["milk"], D(1100))
        self.assertEqual(got.cost["milk"], D(600))
        self.assertEqual(got.rev["meat"], D(22000))  # 10 tonnes at 2000 × 1.1 = 2200.00, with the VAT 2420.00
        self.assertEqual(planned.products["meat"].price_vat, [D("2420.00")] * 2)
        self.assertEqual((got.other_rev, got.other_cost), (self.base_totals.other_rev, self.base_totals.other_cost))

    def test_the_rules_work_on_the_rounded_figure_of_the_previous_year(self):
        economies = m.grow_economies(self.base, self.base_totals, (2028, 2029, 2030), {"milk": D(10)}, {"meat": D("1.025")}, D("1.03"))
        self.assertEqual([economies[y].price["milk"] for y in (2028, 2029, 2030)], [D("110.00"), D("120.00"), D("130.00")])
        self.assertEqual([economies[y].price["meat"] for y in (2028, 2029, 2030)],
                         [D("2050.00"), D("2101.25"), D("2153.78")])  # 2000 × 1.025, then × 1.025 of the rounded price
        self.assertEqual([economies[y].price["rape"] for y in (2028, 2029, 2030)], [D("300")] * 3)  # no rule: the price stays
        self.assertEqual([economies[y].unit["milk"] for y in (2028, 2029, 2030)], [D("61.80"), D("63.65"), D("65.56")])
        self.assertEqual(economies[2028].other_cost_index, D("1.03"))
        got = m.compute(m.plan_year(self.base, self.base_totals, m.Targets(D(20), D(10), D(0), D(0)), economies[2029]))
        self.assertEqual(got.rev["milk"], D(20) * D("120.00"))
        self.assertEqual(got.cost["milk"], D(20) * D("63.65"))

    def test_the_rules_are_checked(self):
        with self.assertRaises(ValueError):
            m.grow_economies(self.base, self.base_totals, (2028,), cost_ratio=D(0))
        with self.assertRaises(ValueError):
            m.grow_economies(self.base, self.base_totals, (2028,), ratio={"milk": D("-1")})
        with self.assertRaises(ValueError):
            m.grow_economies(self.base, self.base_totals, (2028,), step={"milk": D("-10")})

    def test_a_cost_that_varies_over_the_year_is_averaged(self):
        original = inputs(meat=(1, 2000, 2200, 1000))
        varying = m.Product([D(1), D(3)], [D(2000)] * 2, [D(2200)] * 2, [D(1000), D(2000)])
        base = m.Inputs({**original.products, "meat": varying}, original.fat, original.other_rev, original.other_rev_vat, original.other_cost)
        planned = m.plan_year(base, m.compute(base), m.Targets(D(0), D(8), D(0), D(0)))
        self.assertEqual(planned.products["meat"].cost, [D("1750.00")] * 2)  # (1 × 1000 + 3 × 2000) / 4 tonnes, flat over the year

    def test_a_year_without_an_economy_keeps_the_prices(self):
        twice = m.Targets(D(20), D(20), D(4), D(8))  # double the tonnes of the base
        got = m.all_totals(self.base, {2028: twice}, {2029: m.Economy({}, {})})[2028]
        for name in m.PRODUCTS:
            self.assertEqual(got.rev[name], self.base_totals.rev[name] * 2)
            self.assertEqual(got.rev_vat[name], self.base_totals.rev_vat[name] * 2)
            self.assertEqual(got.cost[name], self.base_totals.cost[name] * 2)
        self.assertEqual(got.other_rev, self.base_totals.other_rev)


class FormFiguresTests(unittest.TestCase):
    @staticmethod
    def totals(products: dict[str, tuple[str, str, str]], other=("0", "0", "0")) -> m.Totals:
        """A year from the revenue, the revenue with VAT and the cost of the products given; the other products are zero."""
        zero = {n: D(0) for n in m.PRODUCTS}
        given = {n: tuple(D(v) for v in products.get(n, ("0", "0", "0"))) for n in m.PRODUCTS}
        return m.Totals(zero, zero, {n: g[0] for n, g in given.items()}, {n: g[1] for n, g in given.items()},
                        {n: g[2] for n, g in given.items()}, *(D(v) for v in other))

    FIGURES = {"rape": ("1000000", "1100000", "800600"), "milk": ("7999400", "9398680", "7698800")}
    OTHER = ("1200", "1320", "500")  # 9 000,6 / 10 500 / 8 500,4 thousand rubles in total

    def test_thousand_rubles_as_whole_numbers_and_the_profit_as_their_difference(self):
        f = m.form_figures(self.totals(self.FIGURES, self.OTHER))
        self.assertEqual(f["rev_vat"], D(10500))
        self.assertEqual(f["rev"], D(9001))
        self.assertEqual(f["cost"], D(8500))
        self.assertEqual(f["profit"], D(501))  # 9001 - 8500 as the form counts it, though the exact profit is 500.7
        self.assertEqual(f["plant"], D(199))  # rapeseed: 1 000 - 800.6
        self.assertEqual(f["livestock"], D(301))  # milk: 7 999.4 - 7 698.8

    def test_the_percentages_are_counted_from_the_rounded_figures(self):
        f = m.form_figures(self.totals(self.FIGURES, self.OTHER))
        self.assertEqual(f["profitability"], D("5.9"))  # 501 / 8500
        self.assertEqual(f["sales"], D("4.8"))  # 501 / 10500

    def test_the_figures_are_whole_or_tenths(self):
        f = m.form_figures(self.totals({"milk": ("12345678", "13580246", "12111111")}))
        for key in ("rev_vat", "rev", "cost", "profit", "plant", "livestock"):
            self.assertEqual(f[key], f[key].to_integral_value())
        for key in ("profitability", "sales"):
            self.assertEqual(f[key], m.q(f[key], "0.1"))


@unittest.skipUnless(CALC.exists() and FORM.exists(), "the input workbooks are not in in/")
class AgainstTheWorkbooks(unittest.TestCase):
    def setUp(self):
        from openpyxl import load_workbook
        self.load = load_workbook
        self.wb = load_workbook(CALC)
        self.base = m.read_inputs(self.wb, 2027)

    def test_the_model_reproduces_the_calculator_of_2027_to_a_kopeck(self):
        m.check_against_cache(self.load(CALC, data_only=True), 2027, m.compute(self.base))

    def test_the_annual_tonnes_of_2027_in_the_form_are_those_of_the_calculator(self):
        wf, wv = self.load(FORM), self.load(FORM, data_only=True)
        plan = m.read_plan(wf[m.FORM_SHEET], wv[m.FORM_SHEET], self.base); targets = plan.targets
        t = m.compute(self.base)
        self.assertEqual(targets[2027].milk_t, t.tonnes["milk"])
        self.assertEqual(targets[2027].meat_t, t.tonnes["meat"])
        self.assertEqual(targets[2027].rape_t, t.tonnes["rape"])
        self.assertEqual(targets[2027].grain_t, t.tonnes["grain"])
        self.assertEqual(m.form_year_columns(wf[m.FORM_SHEET], wv[m.FORM_SHEET]), {2027: "F", 2028: "I", 2029: "K", 2030: "M"})

    def test_the_layout_is_recognised(self):
        m.check_layout(self.wb, 2027)


if __name__ == "__main__":
    unittest.main()
