"""Scenario table of the average headcount of 2027: what a figure gives to the conditions of the approval of the plan.

The headcount is the only moving figure: the revenue of the plan (17 775 with VAT), the wage targets (3 264 rubles on the
average of 2027 — 109,8 % to the estimate of 2026) and the value added of the form (4 780 thousand rubles) stay. For every
average headcount of the year the monthly path keeps its shape (bp/sources.headcount_path: the seasonal hiring from April),
the wages are calibrated to the quarterly targets, and the table shows:
  * the revenue per a worker and its rate to the estimate of 2026 — 105,0 in the form «ТЭП (2)» and 16 387 / 154,7 by the
    actual headcount of 11 months (the condition: not below 100 %, with a margin of a couple of percent);
  * the coefficient of the rate of the revenue per a worker to the rate of the average wage (above 1,0 at the approval)
    and the average wage at which it would be 1,0;
  * the gross output in comparable prices and the value added per a worker;
  * the payroll fund of the staff and the change of the labour costs with the contributions against the form (172).

usage: python -I scripts/hc_scenarios.py [average headcount ...]     (by default: the form, the revision and their neighbours)
"""
import sys
from pathlib import Path

sys.stdout.reconfigure(encoding="utf-8")
sys.path.insert(0, str(Path(__file__).resolve().parent))
from bp.sources import (FACT_Q, HC_ACTUAL_11M_2026, HC_FORM_2027, HC_TOTAL_2027, REV_2027, REV_EMP_MIN, VA_TOTAL_2027,  # noqa: E402
                        VP_2027, WAGE_TARGET_CUM, fact_value, headcount_path, payroll_fund, rev_emp_rate)

CONTRACT_2027 = 84.0  # the contractors and the external part-timers of 2027, thousand rubles (7 a month)
CONTRIB_RATE = 0.31  # the social contributions: the share of the payroll fund
COLUMNS = ("hc", "jan", "q1", "dec", "hc_rate", "rev_emp", "rev_emp_rate", "rev_emp_rate_actual", "k_wage", "wage_max", "vp_emp",
           "vp_emp_rate", "va_emp", "fund", "labour_delta")


def max_headcount(rate: float = REV_EMP_MIN) -> float:
    """The highest average headcount at which the revenue per a worker keeps the share `rate` of the estimate of 2026."""
    return REV_2027 / (fact_value("rev_emp") * rate)


def labour_cost(total: float) -> float:
    """The payroll fund with the contractors and the social contributions of the year, thousand rubles."""
    return (payroll_fund(headcount_path(total)) + CONTRACT_2027) * (1 + CONTRIB_RATE)


def scenario(total: float) -> dict:
    path = headcount_path(total)
    hc26, wage26, wage27 = fact_value("hc"), fact_value("wage"), WAGE_TARGET_CUM[3]
    vp_emp26 = fact_value("vp") / fact_value("hc")
    rate = rev_emp_rate(total)
    return {
        "hc": total, "jan": path[0], "q1": sum(path[:3]) / 3, "dec": path[-1], "hc_rate": total / hc26 * 100,
        "rev_emp": REV_2027 / total, "rev_emp_rate": rate,
        "rev_emp_rate_actual": rate * fact_value("rev_emp") * HC_ACTUAL_11M_2026 / fact_value("rev"),
        "k_wage": rate / (wage27 / wage26 * 100), "wage_max": wage26 * rate / 100,
        "vp_emp": VP_2027["total"] / total, "vp_emp_rate": VP_2027["total"] / total / vp_emp26 * 100,
        "va_emp": VA_TOTAL_2027 / total, "fund": payroll_fund(path), "labour_delta": labour_cost(total) - labour_cost(HC_FORM_2027),
    }


HEAD = (("hc", "числ."), ("jan", "янв."), ("q1", "I кв."), ("dec", "дек."), ("hc_rate", "темп числ., %"),
        ("rev_emp", "выручка на 1 работающего"), ("rev_emp_rate", "к оценке 2026 (105,0)"), ("rev_emp_rate_actual", "к 16 387 / 154,7"),
        ("k_wage", "коэффициент к темпу ЗП"), ("wage_max", "ЗП при коэффициенте 1,0"), ("vp_emp", "ВП на 1 работника"),
        ("vp_emp_rate", "темп ВП на 1 работника"), ("va_emp", "ДС на 1 работающего"), ("fund", "ФОТ списочного состава"),
        ("labour_delta", "оплата труда с отчислениями к форме"))
FORMATS = {"hc": "{:>6.0f}", "jan": "{:>6.1f}", "q1": "{:>6.1f}", "dec": "{:>6.1f}", "hc_rate": "{:>7.1f} %", "rev_emp": "{:>8.1f}",
           "rev_emp_rate": "{:>8.1f} %", "rev_emp_rate_actual": "{:>8.1f} %", "k_wage": "{:>8.3f}", "wage_max": "{:>8.0f} руб.",
           "vp_emp": "{:>8.1f}", "vp_emp_rate": "{:>8.1f} %", "va_emp": "{:>8.1f}", "fund": "{:>8.1f} тыс. руб.",
           "labour_delta": "{:>+8.1f} тыс. руб."}
NOTES = (
    f"форма «ТЭП (2)» от 08.12.2026: {HC_FORM_2027:.0f} чел., выручка на 1 работающего {rev_emp_rate(HC_FORM_2027):.1f} % "
    f"(в файле экономиста — 98,4 %); пересмотр от 13.12.2026: {HC_TOTAL_2027:.0f} чел., {rev_emp_rate(HC_TOTAL_2027):.1f} %",
    f"пороги средней численности: выручка на 1 работающего не ниже 100 % — до {max_headcount(1.0):.1f} чел., "
    f"не ниже {REV_EMP_MIN * 100:.0f} % — до {max_headcount():.1f} чел.,",
    f"   не ниже темпа заработной платы ({WAGE_TARGET_CUM[3] / fact_value('wage') * 100:.1f} %, коэффициент 1,0) — до "
    f"{max_headcount(WAGE_TARGET_CUM[3] / fact_value('wage') * 100 / 100):.1f} чел.; ВП на 1 работника не ниже 100 % — до "
    f"{VP_2027['total'] / (fact_value('vp') / fact_value('hc')):.1f} чел.",
    f"фактическая среднесписочная численность за январь–ноябрь 2026 года — {HC_ACTUAL_11M_2026}, то есть октябрь–ноябрь — около "
    f"{(HC_ACTUAL_11M_2026 * 11 - FACT_Q['hc'][2] * 9) / 2:.1f} человек в месяц (накопленная за 9 месяцев — {FACT_Q['hc'][2]})",
    "оплата труда с отчислениями = (ФОТ списочного состава + договорники) × (1 + отчисления); к форме — разница с численностью формы",
)


def render(totals) -> str:
    rows = [scenario(total) for total in totals]
    width = max(len(label) for _, label in HEAD) + 1
    lines = [" " * width + "".join(f"{label:>24}" for _, label in HEAD)]
    for row in rows:
        lines.append(f"{row['hc']:>{width}.0f}" + "".join(FORMATS[key].format(row[key]).rjust(24) for key, _ in HEAD[1:]))
    lines.extend(NOTES)
    return "\n".join(lines)


def main() -> None:
    totals = [float(x) for x in sys.argv[1:]] or sorted({HC_FORM_2027, HC_TOTAL_2027, HC_TOTAL_2027 + 1, HC_TOTAL_2027 - 1,
                                                          HC_TOTAL_2027 - 2, HC_TOTAL_2027 - 5, HC_TOTAL_2027 - 10}, reverse=True)
    print(render(totals))


if __name__ == "__main__":
    main()
