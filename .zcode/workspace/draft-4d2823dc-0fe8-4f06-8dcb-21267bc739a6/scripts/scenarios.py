"""The figures of the form under the rules of the planner, and what it takes to keep the profit (a look before building).

usage: python -I scenarios.py <calc 2027.xlsx> <form.xlsx> [--price-step milk=10] [--price-ratio meat=1.025] [--cost-ratio 1.03]
Prints the figures of the form for: the prices and costs of 2027; the rules given; and, when the costs grow, the step of
the milk price that keeps the profit of every year on the level of the «2027 prices» variant (the profit is linear in it).
"""
import sys
from decimal import Decimal as D
from pathlib import Path

from openpyxl import load_workbook

sys.stdout.reconfigure(encoding="utf-8")
sys.path.insert(0, str(Path(__file__).resolve().parent))
from tep_calc import build_form as bf  # noqa: E402
from tep_calc import model as m  # noqa: E402
from tep_calc.rules import Rules, ru  # noqa: E402

YEARS = bf.YEARS


def figures(base, plan, economies) -> dict[int, dict]:
    return {year: m.form_figures(t) for year, t in m.all_totals(base, plan, economies).items()}


def line(name, f):
    cells = " | ".join(f"{y}: {f[y]['rev_vat']} / {f[y]['rev']} / {f[y]['cost']} / {f[y]['profit']} "
                       f"({f[y]['plant']}, {f[y]['livestock']}) {f[y]['profitability']} %" for y in YEARS)
    return f"{name}: {cells}"


def keep_profit_step(base, base_totals, plan, rules: Rules, target: dict[int, D]) -> dict[int, D]:
    """The step of the milk price (rubles a tonne a year) with which every year reaches the profit `target[year]`
    under the other rules; the profit is linear in the step, so two points give the answer."""
    def profit_at(step: D) -> dict[int, D]:
        r = Rules({**rules.step, "milk": step}, rules.ratio, rules.cost_ratio)
        return {y: m.all_totals(base, plan, r.economies(base, base_totals, YEARS))[y].profit_total for y in YEARS}
    zero, thousand = profit_at(D(0)), profit_at(D(1000))
    return {y: D(1000) * (target[y] - zero[y]) / (thousand[y] - zero[y]) for y in YEARS}


if __name__ == "__main__":
    calc, form = Path(sys.argv[1]), Path(sys.argv[2])
    arg = lambda name: sys.argv[sys.argv.index(name) + 1] if name in sys.argv else None  # noqa: E731
    rules = Rules.parse(arg("--price-step"), arg("--price-ratio"), arg("--cost-ratio"))
    wb = load_workbook(calc)
    m.check_layout(wb, 2027)
    base = m.read_inputs(wb, 2027)
    base_totals = m.compute(base)
    m.check_against_cache(load_workbook(calc, data_only=True), 2027, base_totals)
    wf, wv = load_workbook(form), load_workbook(form, data_only=True)
    plan = m.read_plan(wf[m.FORM_SHEET], wv[m.FORM_SHEET], base)
    print("format: год: выручка с НДС / без НДС / себестоимость / прибыль (раст., жив.) рентабельность — тысяч рублей")
    frozen = figures(base, plan, {})
    print(line("A. цены и себестоимость 2027        ", frozen))
    given = figures(base, plan, rules.economies(base, base_totals, YEARS))
    print(line("B. правила как заданы               ", given))
    if rules.cost_ratio != m.ONE:
        step = keep_profit_step(base, base_totals, plan, rules, {y: frozen[y]["profit"] * 1000 for y in YEARS})
        print("   шаг цены молока, держащий прибыль варианта A при прочих правилах, руб./т в год: "
              + ", ".join(f"{y} — {ru(step[y], '0.1')} ({ru(step[y] / 10, '0.1')} коп./кг)" for y in YEARS))
        steady = D(round(float(step[YEARS[-1]])))  # one step for all the years, rounded
        fixed = figures(base, plan, Rules({**rules.step, "milk": steady}, rules.ratio, rules.cost_ratio).economies(base, base_totals, YEARS))
        print(line(f"C. себест. ×{ru(rules.cost_ratio, '0.000')}, молоко +{ru(steady, '1')} руб./т", fixed))
        free = figures(base, plan, Rules(rules.step, rules.ratio, m.ONE).economies(base, base_totals, YEARS))
        print(line("D. себестоимость 2027, цены как заданы", free))
