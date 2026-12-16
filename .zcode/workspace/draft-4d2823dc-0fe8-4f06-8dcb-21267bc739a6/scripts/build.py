"""Build the calculator 2027-2030 and the form with 2028-2030 from the calculator of 2027 and the filled form.

    python -I scripts/build.py <calculator 2027.xlsx> <filled form.xlsx> <work dir> <out dir>
                              [--price-step milk=10] [--price-ratio meat=1.025] [--cost-ratio 1.03]
                              [--headcount 162 | 2028=162,2029=164,2030=164] [--no-fix-2027]

The rules of the prices and the unit costs are those of tep_calc.rules.py; without them the forecast years keep the
prices and the costs of 2027. The tonnes come from the form (rows 18-19 as they are; rapeseed and grain in the share of
the harvest of 2027, i.e. +3 % / +5 % / +5 %). `--headcount` types the headcount of the forecast years (without it the
form keeps what it has); by default F51 gets the livestock profit of the calculator.

Steps: the model (in Decimal) -> the calculator workbook (sheets of 2028-2030 + «СВОД») -> the copy of the form ->
both recalculated with LibreOffice -> the results injected as cached values -> the checks of verify.py.
The originals are not touched; <work dir> holds the intermediate files, <out dir> the two deliverables.
"""
from __future__ import annotations

import argparse
import sys
from decimal import Decimal
from pathlib import Path

from openpyxl import load_workbook

sys.stdout.reconfigure(encoding="utf-8")
sys.path.insert(0, str(Path(__file__).resolve().parent))
from tep_calc import build_calc as bc  # noqa: E402
from tep_calc import build_form as bf  # noqa: E402
from tep_calc import model as m  # noqa: E402
from tep_calc import office, verify  # noqa: E402
from tep_calc.rules import Rules, ru  # noqa: E402

CALC_NAME = "КАЛЬКУЛЯТОР ВЫРУЧКИ по филиалу БУБНЫ 2027-2030.xlsx"
FORM_NAME = "форма сх 2026-2030 (заполненная) с расчётом 2028-2030.xlsx"


def load_model(calc: Path, form: Path):
    """The inputs of 2027, the plan of the form and the totals of 2027 (the model reproduces the customer's calculator)."""
    wb = load_workbook(calc)
    m.check_layout(wb, 2027)
    base = m.read_inputs(wb, 2027)
    base_totals = m.compute(base)
    m.check_against_cache(load_workbook(calc, data_only=True), 2027, base_totals)
    wf, wv = load_workbook(form), load_workbook(form, data_only=True)
    return base, base_totals, m.read_plan(wf[m.FORM_SHEET], wv[m.FORM_SHEET], base), wv[m.FORM_SHEET]


def parse_headcount(text: str | None, base: Decimal) -> dict[int, Decimal] | None:
    if not text:
        return None
    if "=" not in text:
        return {year: Decimal(text) for year in bf.YEARS}
    headcount = {year: base for year in bf.YEARS}
    headcount.update({int(p.split("=")[0]): Decimal(p.split("=")[1]) for p in text.split(",") if p})
    return headcount


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("calc", type=Path)
    ap.add_argument("form", type=Path)
    ap.add_argument("work", type=Path)
    ap.add_argument("out", type=Path)
    ap.add_argument("--price-step", help="milk=10 — rubles added to the price of a tonne every year")
    ap.add_argument("--price-ratio", help="meat=1.025 — the price of a product × this every year")
    ap.add_argument("--cost-ratio", help="1.03 — every unit cost × this every year")
    ap.add_argument("--headcount", help="162 — one number for the three years, or 2028=162,2029=164,2030=164")
    ap.add_argument("--no-fix-2027", action="store_true", help="leave F51 (the livestock profit of 2027) as it is")
    ap.add_argument("--no-office", action="store_true", help="build only, without LibreOffice (a quick look)")
    args = ap.parse_args()
    args.work.mkdir(parents=True, exist_ok=True)
    log = []

    def say(text: str) -> None:
        log.append(text)
        print(text)

    base, base_totals, plan, ws_values = load_model(args.calc, args.form)
    rules = Rules.parse(args.price_step, args.price_ratio, args.cost_ratio)
    economies = rules.economies(base, base_totals, bf.YEARS)
    price_notes = rules.notes(economies)
    totals = m.all_totals(base, plan, economies)
    figures = {year: m.form_figures(t) for year, t in totals.items()}
    headcount = parse_headcount(args.headcount, m.dec(ws_values["F55"].value))

    say("== assumptions")
    for note in bc.notes(plan, price_notes, base, base_totals)[:3]:
        say("   " + note)
    say("== figures of the form (thousand rubles; the profit = the revenue - the cost of the form)")
    for year, f in sorted(figures.items()):
        t = totals[year]
        say(f"{year}: с НДС {f['rev_vat']}, б/НДС {f['rev']}, себестоимость {f['cost']}, прибыль {f['profit']} "
            f"(раст. {f['plant']}, жив. {f['livestock']}), рентабельность {f['profitability']} %, продаж {f['sales']} %")
        if year > 2027:
            workers = headcount[year] if headcount else m.dec(ws_values[f"{m.FORM_YEAR_COLS[year]}55"].value)
            say(f"       молоко: цена {ru(t.rev['milk'] / t.paid['milk'], '0.01')} руб./т, себестоимость {ru(t.cost['milk'] / t.paid['milk'], '0.01')} "
                f"руб./т; выручка на 1 работника: {m.q(f['rev_vat'] / workers, '0.01')} при численности {m.q(workers, '0.01')}")

    calc_build, form_build = args.work / "calc_build.xlsx", args.work / "form_build.xlsx"
    say("== the calculator workbook")
    bc.build(args.calc, args.form, calc_build, economies, price_notes)
    say(f"built {calc_build}")
    say("== the form")
    for edit in bf.build(args.form, form_build, figures, headcount, fix_2027=not args.no_fix_2027):
        say("   " + edit)
    say(f"built {form_build}")
    if args.no_office:
        return 0

    say("== LibreOffice")
    calc_final, form_final = args.out / CALC_NAME, args.out / FORM_NAME
    for build, final in ((calc_build, calc_final), (form_build, form_final)):
        calculated = office.recalc(build, args.work / (build.stem + "_recalc.xlsx"))
        filled, missing = office.inject(build, calculated, final)
        say(f"{final.name}: {filled} formula cells got their cached values" + (f", {missing} without a result" if missing else ""))

    say("== checks")
    problems = verify.check_calculator(calc_final, args.calc, totals, plan, economies)
    problems += verify.check_form(form_final, args.form, figures, headcount, fix_2027=not args.no_fix_2027)
    for p in problems:
        say("   PROBLEM " + p)
    say("all checks passed" if not problems else f"{len(problems)} problems")
    (args.work / "build_log.txt").write_text("\n".join(log), encoding="utf-8")
    return 1 if problems else 0


if __name__ == "__main__":
    raise SystemExit(main())
