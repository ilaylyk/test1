"""Check control figures of the recalculated build against the targets.

usage: python -I scripts/bp/verify.py work/build_recalc.xlsx work/build.registry.json work/verify_report.txt
"""
import json
import re
import sys
from pathlib import Path

from openpyxl import load_workbook

sys.stdout.reconfigure(encoding="utf-8")
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))  # the isolated mode (-I) does not add the script directory
from bp.justify import KNOWN, NBSP, PH, Values, render_text  # noqa: E402
from bp.labor import AUP_2026, WORKERS_SHARE  # noqa: E402
from bp.sources import (HC_2027, HC_Q_CUM, HC_TOTAL_2027, NET_PATH_CELLS, REV_EMP_MIN, VA_TOTAL_2027, fact_value, net_path,  # noqa: E402
                        payroll_fund, va_emp_path)

ERRORS = ("#DIV/0!", "#REF!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!", "Err:")
HC26 = fact_value("hc")  # the average headcount of the estimate of 2026 (154,0)
FUND27 = payroll_fund()  # the payroll fund of the staff of 2027, thousand rubles
FUND_ALL27 = FUND27 + 84  # with the contractors and the external part-timers
HC27_GROWTH = round(HC_TOTAL_2027 / HC26 * 100, 1)  # to the estimate of 2026

REV75, COST74, FIN76, PLAN77 = "ВЫРУЧКА ТОВАРН 7.5", "СЕБЕСТ ТОВАРНОЙ 7.4", "ФИН ПЛАН 7.6", "ПЛАН РЕАЛИЗ 7.7"
ASM, FACT = "К_ДОПУЩЕНИЯ 2027", "К_ФАКТ 2026"
Q74, Q75 = ("M", "Q", "U"), ("Y", "AC", "AG")  # quarter columns of 7.4 / 7.5 (values of the quarter itself)
T11, T23, T13C = "РЕАЛИЗАЦИЯ РАСТЕНИЕВОДСТВА 11", "ПРОГРАММА РЕАЛИЗАЦИИ ЖИВОТН. 23", "ПРОИЗВОДСТВО И СБСТ РАСТЕН. 13"
NZP, VSP, BAL, FEED, RECIPE = ("НЕЗАВЕРШЕННОЕ ПРОИЗВОДСТВО 16", "ВСПОМОГАТЕЛЬНОЕ РАСТЕНИЕВОДСТВО", "БАЛАНС ПРОДУКЦИИ РАСТЕН. 17",
                               "РАСЧЕТ ПОТРЕБНОСТИ В КОРМАХ", "рецепт комбикорма")
MTZ12, MTZ24 = "РАСЧЕТ МТЗ + ДОРАБОТКА 12", "РАСЧЕТ МТЗ растениеводство 24"
C25, W26 = "СЕБЕСТОИМОСТЬ ЖИВОТНОВОДСТВА 25", "ЖИВОЙ ВЕС 26"
T28, T29 = "ТАБЛИЦА 28", "ТАБЛИЦА 29"
CASH_M, CASH_Y, CASH_26, PURCH = "баланс доходов и расходов помес", "Баланс", "баланс д и р помес 2026", "К_ЗАКУПКИ 2027"
ZAK_CMP = "ПЛАН ЗАКУПОК 2027 к 2026"  # the approved comparison: the plan of purchases of 2026 by service (the base of the purchases)
F51, F52, F53, F55, F47, F48, F49, ZP, TRUD, DBST = ("51 (затрт)", "52 (ДС)", "53 (амортиз)", "55 (налоги)", "табл 47 техн", "48 (оборуд)",
                                                     "49 (рем техн)", "Зар плата", "ТРУД 37", "ДБ-ст")
BUILT = (REV75, COST74, FIN76, PLAN77, ASM, FACT, "ВЫРУЧКА 2027", "СЕБЕСТОИМОСТЬ 2027", "ПРИБЫЛЬ ОТ РЕАЛИЗАЦИИ 2027",
         "ПРИБЫЛЬ 54", "ТРУД 37", "ПЛАН ПО ЗП", "ОСНОВНЫЕ ПОКАЗАТЕЛИ 6.8", "ТАБЛИЦА 13", "ВП2026",
         T11, T23, T13C, NZP, VSP, BAL, FEED, RECIPE, MTZ12, MTZ24, C25, W26, T28, T29,
         CASH_M, CASH_Y, CASH_26, PURCH, F51, F52, F53, F55, F47, F48, F49, ZP, DBST, "ОБОСНОВАНИЕ ТЕМПОВ",
         "К_МЗ 2027", "МАТЗАТРАТЫ на производство", "ЗАТРАТЫ НА ПРО-ВО и РЕАЛИЗАЦИЮ")
TMV = ("G", "H", "J", "L", "N", "P", "R", "T", "V", "X", "Z", "AB")  # the months of ТАБЛИЦА 13
REV, COST, VAT, PROFIT = 17775.03, 15617.81, 1616.54, 540.68  # the totals of the model (thousand rubles; the form: 17 775 / 15 618 / 541)
REV_EMP27 = round(round(REV / HC_TOTAL_2027, 1) / 105.0 * 100, 1)  # as form 6.8 counts the rate of the revenue per a worker: its level rounded to 0,1 against 105,0
# the share of АУП of form ТРУД 37: the number is rounded to a whole person, then divided by the headcount; the growth column is the change in p.p.
AUP_SHARE_CHANGE = round(round(AUP_2026 * HC_TOTAL_2027 / WORKERS_SHARE[1]) / HC_TOTAL_2027 * 100
                         - round(AUP_2026 * HC26 / WORKERS_SHARE[1]) / HC26 * 100, 1)
# the figures of the form (лист «ТЭП (2)»; the headcount of 2027 — the revision of 13.12.2026) against the summary form 6.8: the row -> (the estimate of 2026, the plan of 2027)
FORM_68 = {6: (3794, 3974), 7: (1180, 1180), 8: (8758, 9371), 9: (7426, 7854), 12: (684.0, 776.9), 13: (725, 790), 14: (8148, 8808),
           15: (638.7, 693.2), 17: (840, 900), 18: (400, 400), 21: (400, 500), 24: (725, 675), 26: (50.7, 54.4), 29: (292.9, 284.0),
           35: (9177, 14256), 36: (62.8, 63.8), 40: (22421.43, 23094.07), 41: (154, HC_TOTAL_2027), 43: (16387, REV), 45: (14897, 16159),
           46: (14532, COST), 47: (365, PROFIT), 49: (2.5, 3.5), 50: (94, 304.0), 51: (154, HC_TOTAL_2027), 52: (2972.6, 3264.0),
           53: (105.0, round(REV / HC_TOTAL_2027, 1)), 57: (5900, 13664), 58: (5900, 13664), 59: (0, 0), 60: (23.6, VA_TOTAL_2027 / HC_TOTAL_2027)}


def main() -> None:
    path, reg_path, out = sys.argv[1:4]
    wb = load_workbook(path, data_only=True)
    reg = json.loads(open(reg_path, encoding="utf-8").read())
    asm, facts = reg["asm"], reg["facts"]
    lines, failures = [], 0

    def v(sheet, addr):
        return wb[sheet][addr].value

    def check(label, value, expected, tol=0.05):
        nonlocal failures
        ok = isinstance(value, (int, float)) and abs(value - expected) <= tol
        failures += 0 if ok else 1
        shown = f"{value:.4f}" if isinstance(value, (int, float)) else repr(value)
        lines.append(f"{'OK  ' if ok else 'FAIL'} {label:<70} {shown:>14}  (ожидание {expected}, допуск {tol})")

    def show(label, value):
        shown = f"{value:.4f}" if isinstance(value, (int, float)) else repr(value)
        lines.append(f"     {label:<70} {shown:>14}")

    def flag(label, value):
        """A control cell of the workbook itself that has to show OK."""
        nonlocal failures
        failures += 0 if value == "OK" else 1
        lines.append(f"{'OK  ' if value == 'OK' else 'FAIL'} {label:<70} {str(value):>14}")

    def empty(label, items):
        """A list of findings that has to stay empty."""
        nonlocal failures
        failures += 0 if not items else 1
        lines.append(f"{'OK  ' if not items else 'FAIL'} {label:<70} {len(items):>14}")
        lines.extend(f"       {x}" for x in items[:60])

    # the quarterly paths of the assumptions are derived (bp.sources.net_path / va_emp_path): the year is the figure of the form
    profit_cum = [v(PLAN77, c) for c in NET_PATH_CELLS]  # the profit from sales: January–March / June / September / December
    va_emp_2026 = [v(FACT, f"{'BCDE'[i]}{facts['qrow']['va_emp']}") for i in range(4)]
    net_q, va_emp_q = net_path(profit_cum), va_emp_path(va_emp_2026)
    for i, col in enumerate("CDEF"):
        check(f"чистая прибыль нарастающим итогом, квартал {i + 1}: год формы в долях прибыли от реализации", v(ASM, f"{col}{asm['net_q']}"), net_q[i], 0.06)
        check(f"добавленная стоимость на 1 работающего нарастающим итогом, квартал {i + 1}: сезонность 2026 при годе формы",
              v(ASM, f"{col}{asm['va_emp_q']}"), va_emp_q[i], 0.06)

    lines.append("=== 7.5 Выручка ===")
    for addr, name, exp in (("U8", "пшеница", 900 * 450 * 1.1 / 1000), ("U10", "тритикале", 675 * 320 * 1.1 / 1000),
                            ("U13", "соя", 340 * 1150 * 1.1 / 1000), ("U15", "рапс", 1986.336), ("U19", "молоко", 11821.393),
                            ("U20", "мясо", 2846.42), ("U25", "работы и услуги", 7.68), ("U7", "растениеводство", 3099.62),
                            ("U17", "животноводство", 14667.81), ("U23", "прочее", 7.68)):
        check(f"7.5!{addr} {name}", v(REV75, addr), exp, 0.15)
    check("7.5!U29 выручка итого (форма сх: 17 775)", v(REV75, "U29"), REV, 0.1)
    check("7.5!U33 отклонение от плана реализации (допуск 0,1)", v(REV75, "U33"), 0.0, 0.1)
    check("7.5!U35 рентабельность продаж, % (форма сх: 3,5)", v(REV75, "U35"), 3.0, 0.05)
    check("7.5!F29 выручка 2026 оценка", v(REV75, "F29"), 16387, 0.5)
    check("7.5!AQ19 цена молока б/НДС, тыс. руб./т (для СВОД 21!E21)", v(REV75, "AQ19"), 1.12625, 0.001)

    lines.append("=== 7.4 Себестоимость ===")
    check("7.4!I27 себестоимость итого", v(COST74, "I27"), COST, 0.1)
    check("7.4!I31 отклонение от плана себестоимости", v(COST74, "I31"), 0.0, 0.15)
    check("7.4!I27 против формы сх (15 618)", v(COST74, "I27"), 15618, 0.5)
    check("7.4!F27 себестоимость 2026 оценка", v(COST74, "F27"), 14532, 0.5)

    lines.append("=== 7.6 Финплан ===")
    for addr, exp in (("C37", REV), ("D37", COST), ("F37", PROFIT), ("G37", 3.04)):
        check(f"7.6!{addr}", v(FIN76, addr), exp, 0.1)
    for qi, addr in enumerate(("F15", "F25", "F33")):
        show(f"7.6!{addr} прибыль за год по группе {qi + 1}", v(FIN76, addr))
    for addr in ("F38", "F39", "F40", "F41"):
        show(f"7.6!{addr} прибыль за квартал", v(FIN76, addr))

    lines.append("=== 7.7 Помесячно ===")
    for addr, exp in (("C33", REV), ("C35", COST), ("C40", VAT), ("C46", PROFIT)):
        check(f"7.7!{addr}", v(PLAN77, addr), exp, 0.1)
    for addr in ("B33", "C33", "T34", "B35", "C35", "T36", "B40", "C40", "T41", "B46", "C46", "T47"):
        show(f"7.7!{addr}", v(PLAN77, addr))
    check("7.7!C52 остаток ДС на начало года", v(PLAN77, "C52"), 88.6, 0.01)

    lines.append("=== К_ФАКТ 2026 ===")
    tot = facts["by_product"]["total"]["row"]
    for col, exp in zip("DGH", (16387, 14532, 365)):
        check(f"К_ФАКТ!{col}{tot} итог по продуктам", v(FACT, f"{col}{tot}"), exp, 0.5)
    for prod, row in facts["by_product"].items():
        show(f"К_ФАКТ {prod}: кол-во / выручка с НДС / с-с / прибыль",
             [v(FACT, f"{c}{row['row']}") for c in "BDFGH"])

    lines.append("=== К_ДОПУЩЕНИЯ 2027 ===")
    for key, exp, tol in (("rev_total", 17775.112, 0.01), ("cost_total", 15617.805, 0.01), ("vat_total", 1616.551, 0.01),
                          ("profit_total", 540.756, 0.01), ("w_dev", -0.0775, 0.01)):
        check(f"допущение {key}", v(ASM, f"C{asm[key]}"), exp, tol)
    for key, exp in (("net_total", net_q[3]), ("va_emp", VA_TOTAL_2027 / HC_TOTAL_2027), ("help_total", 13664),
                     ("vp_comp", 23094.07), ("vp_comp_crop", 8895.03), ("vp_comp_liv", 14199.04)):
        check(f"допущение {key} (форма сх)", v(ASM, f"C{asm[key]}"), exp, 0.01)
    for key, exp in ((("form_" + k), exp) for k, exp in (("milk_total", 9371), ("milk_yield", 7854), ("adg", 790), ("milk_sold", 8808),
                                                        ("corn_silage", 675), ("feed_total", 14256), ("feed_head", 63.8))):
        check(f"допущение {key}: план 2027 (форма сх)", v(ASM, f"D{asm[key]}"), exp, 0.001)
    show("индексы сопоставимых цен 2027: растениеводство / животноводство", [v(ASM, f"C{asm[k]}") for k in ("vp_idx_crop", "vp_idx_liv")])
    for i, col in enumerate("EHKN"):  # March, June, September, December
        check(f"ЗП нарастающим итогом, квартал {i + 1}", v(ASM, f"{col}{asm['wage_chk']}"), (3050, 3120, 3185, 3264)[i], 0.5)
        check(f"численность нарастающим итогом, квартал {i + 1}", v(ASM, f"{col}{asm['hc_chk']}"), HC_Q_CUM[i], 0.05)
    for key in ("br_profit", "br_net", "br_other", "smeta", "inv_inc", "inv_exp", "lease_sub", "lease_pay", "interest", "subsidy"):
        show(f"мост {key}: I II III IV год", [v(ASM, f"{c}{asm[key]}") for c in "CDEFG"])
    for key in ("fund_all_m", "contrib_m", "cost_m", "output_m", "vp_cur_m", "mat_all_m", "va_m", "invest_m"):
        show(f"год всего {key}", v(ASM, f"O{asm[key]}"))
    show("VA на 1 работающего за год", v(ASM, f"O{asm['va_m']}") / HC_TOTAL_2027)
    show("контроль инвестиций", v(ASM, f"O{asm['invest_m'] + 1}"))

    # monthly 2026 estimate: the cumulative figures of the form
    month = facts["month"]
    for i, col in enumerate("EHKN"):
        n = 3 * i + 3
        check(f"2026 оценка: выручка нарастающим итогом, мес. {n}", v(FACT, f"{col}{month['chk_rev']}"), (3292, 6945, 13252, 16387)[i], 0.5)
        check(f"2026 оценка: численность нарастающим итогом, мес. {n}", v(FACT, f"{col}{month['chk_hc']}"), (147.9, 151.3, 153.4, 154.0)[i], 0.05)
        check(f"2026 оценка: заработная плата нарастающим итогом, мес. {n}", v(FACT, f"{col}{month['chk_wage']}"), (2775.1, 2806.6, 2980.7, 2972.6)[i], 0.5)
        check(f"2026 оценка: прибыль от реализации нарастающим итогом, мес. {n}", v(FACT, f"{col}{month['chk_profit']}"), (6, 55, 368, 365)[i], 0.05)
        check(f"2026 оценка: себестоимость нарастающим итогом, мес. {n}", v(FACT, f"{col}{month['chk_cost']}"), (2957, 6195, 11557, 14532)[i], 0.5)
    show("2026 оценка: выручка на 1 работающего (22,3 / 45,9 / 86,4 / 105,0)",
         [v(FACT, f"{c}{month['chk_rev_emp']}") for c in "EHKN"])

    lines.append("=== ПРИБЫЛЬ 54 ===")
    for addr, exp, tol in (("E6", REV, 0.1), ("E7", VAT, 0.1), ("E9", COST, 0.1), ("E11", PROFIT, 0.1),
                           ("E25", net_q[3], 0.001), ("F25", net_q[0], 0.001), ("G25", net_q[1], 0.001), ("H25", net_q[2], 0.001),
                           ("D6", 16387, 0.5), ("D7", 1490, 0.5), ("D9", 14532, 0.5), ("D11", 365, 0.05), ("D25", 94, 0.001),
                           ("E31", 3.0, 0.05), ("E30", 3.5, 0.05), ("D31", 2.2, 0.05)):
        check(f"54!{addr}", v("ПРИБЫЛЬ 54", addr), exp, tol)
    for addr in ("E12", "E13", "E14", "E15", "E16", "E17", "E18", "E19", "E20", "D12", "D13", "D14", "D15", "E28"):
        show(f"54!{addr}", v("ПРИБЫЛЬ 54", addr))

    lines.append("=== ТРУД 37 / ПЛАН ПО ЗП ===")
    for addr, exp, tol in (("E7", HC_TOTAL_2027, 0.05), ("E24", FUND_ALL27, 0.5), ("E26", 84, 0.5), ("E27", 3264.0, 0.5),
                           ("F7", HC_Q_CUM[0], 0.05), ("G7", HC_Q_CUM[1], 0.05), ("H7", HC_Q_CUM[2], 0.05),
                           ("F27", 3050, 0.5), ("G27", 3120, 0.5), ("H27", 3185, 0.5),
                           ("D7", 154.0, 0.05), ("D27", 2972.6, 0.5)):
        check(f"37!{addr}", v("ТРУД 37", addr), exp, tol)
    zp = reg["zp"]
    check("ПЛАН ПО ЗП: ЗП 2027 год", v("ПЛАН ПО ЗП", f"Y{zp['y2027']['wage']}"), 3264.0, 0.5)
    check("ПЛАН ПО ЗП: численность 2027 год", v("ПЛАН ПО ЗП", f"Y{zp['y2027']['hc']}"), HC_TOTAL_2027, 0.05)
    check("ПЛАН ПО ЗП: рост заработной платы за 2027 год, %", v("ПЛАН ПО ЗП", f"Y{zp['y2027']['wage'] + 9}"), 109.8, 0.05)
    check("ПЛАН ПО ЗП: рост фонда ЗП за 2027 год, % (с договорниками, как в блоке)", v("ПЛАН ПО ЗП", f"Y{zp['y2027']['wage'] + 8}"),
          round(FUND_ALL27 / 5569.3648 * 100, 1), 0.3)
    check("ПЛАН ПО ЗП: ЗП 2026 год", v("ПЛАН ПО ЗП", f"Y{zp['y2026']['wage']}"), 2972.6, 0.5)
    check("ПЛАН ПО ЗП: численность 2026 год", v("ПЛАН ПО ЗП", f"Y{zp['y2026']['hc']}"), 154.0, 0.05)
    check("ПЛАН ПО ЗП: выручка 2027 год", v("ПЛАН ПО ЗП", f"Y{zp['y2027']['rev']}"), REV, 0.1)
    titles = [v("ПЛАН ПО ЗП", f"A{r}") for r in range(1, 40)]
    texts = [t for t in titles if isinstance(t, str)]
    empty("ПЛАН ПО ЗП: только оценка 2026 и план 2027 (нет блоков 2023 / 2025, оба заголовка на месте)",
          [f"A{r} = {t}" for r, t in enumerate(titles, 1) if t in (2023, 2024, 2025)]
          + [x for x, found in (("нет заголовка блока 2026", any("2026 году (оценка)" in t for t in texts)),
                                ("нет заголовка блока 2027", any("2027 году (план)" in t for t in texts))) if not found])
    show("ПЛАН ПО ЗП: удельный вес ФЗП в выручке 2027, % (год)", v("ПЛАН ПО ЗП", f"Y{zp['y2027']['rev'] + 1}"))

    S68, T13, VP = "ОСНОВНЫЕ ПОКАЗАТЕЛИ 6.8", "ТАБЛИЦА 13", "ВП2026"
    lines.append("=== ВП2026 ===")
    for addr in ("I13", "K13", "I39", "K39", "I40", "K40", "L40"):
        show(f"ВП2026!{addr}", v(VP, addr))
    for addr, exp in (("I40", 22421.43), ("I39", 8635.95), ("I13", 13785.48), ("K40", 23094.07), ("K39", 8895.03), ("K13", 14199.04)):
        check(f"ВП2026!{addr} = форма сх", v(VP, addr), exp, 0.05)
    check("ВП2026!L40 темп плана к оценке 2026, % (форма сх: 103)", v(VP, "L40"), 103.0, 0.05)

    lines.append("=== ТАБЛИЦА 13 ===")
    for addr, exp, tol in (("E55", REV, 0.1), ("D55", 16387, 0.5), ("E60", COST, 0.1), ("D60", 14532, 0.5),
                           ("E65", PROFIT, 0.1), ("D65", 365, 0.05), ("E76", net_q[3], 0.001), ("D76", 94, 0.001),
                           ("E78", 3.0, 0.05), ("D78", 2.2, 0.05), ("E77", 3.5, 0.05),
                           ("E90", HC_TOTAL_2027, 0.05), ("D90", 154.0, 0.05), ("E91", 3264.0, 0.5), ("D91", 2972.6, 0.5),
                           ("E57", REV / HC_TOTAL_2027, 0.05), ("D57", 105.0, 0.05), ("E64", round(VA_TOTAL_2027 / HC_TOTAL_2027, 1), 0.05),
                           ("D64", 23.6, 0.05), ("E106", 12412, 0.01), ("AC55", REV, 0.1), ("E46", v(VP, "K40"), 0.001),
                           ("E63", VA_TOTAL_2027, 0.01), ("E107", 13664, 0.01),
                           ("E81", FUND_ALL27, 0.5), ("E95", FUND27, 0.5), ("E97", 84, 0.5), ("E99", 800, 0.5),
                           ("E103", 700, 0.5), ("D68", 704.4, 0.05), ("D75", -610.4, 0.05)):
        check(f"Т13!{addr}", v(T13, addr), exp, tol)
    for addr in ("K55", "Q55", "W55", "AC55", "K60", "Q60", "W60", "AC60", "K65", "Q65", "W65", "AC65", "K76", "Q76", "W76",
                 "E45", "E54", "E63", "E79", "E82", "E84", "D54", "D63", "D79", "D81", "F51"):
        show(f"Т13!{addr}", v(T13, addr))
    for col, exp in zip(("K", "Q", "W", "AC"), net_q):  # net profit cumulative by quarter
        check(f"Т13!{col}76 чистая прибыль нарастающим итогом", v(T13, f"{col}76"), exp, 0.001)
    for r68, r13 in ((6, 9), (7, 11), (8, 12), (9, 13), (12, 16), (13, 18), (14, 19), (15, 20)):  # ТАБЛИЦА 13 and 6.8 hold the
        for col, exp in (("D", FORM_68[r68][0]), ("E", FORM_68[r68][1])):  # same indicators in different rows: both follow the form
            check(f"Т13!{col}{r13} = форма сх ({exp:g})", v(T13, f"{col}{r13}"), exp, 0.5)
    for r in (12, 13, 19):  # the months of the plan keep the pattern of the programme and add up to the year of the form
        check(f"Т13!AA{r} + AB{r} (11 месяцев и декабрь) = году формы", (v(T13, f"AA{r}") or 0) + (v(T13, f"AB{r}") or 0), v(T13, f"E{r}"), 0.05)
    check("Т13!S18 среднесуточный привес за 9 месяцев не выше года формы", 1 if 0 < v(T13, "S18") <= v(T13, "E18") + 0.5 else 0, 1)

    lines.append("=== ОСНОВНЫЕ ПОКАЗАТЕЛИ 6.8 ===")
    for addr, exp, tol in (("E61", 12412, 0.01), ("E40", v(VP, "K40"), 0.001)):
        check(f"6.8!{addr}", v(S68, addr), exp, tol)
    lines.append("--- 6.8 против формы сх (лист «ТЭП (2)»): оценка 2026 / план 2027")
    for r, (d, e) in FORM_68.items():  # every indicator of the form that 6.8 holds: both years
        name = wb[S68][f"B{r}"].value
        for col, exp in (("D", d), ("E", e)):
            # a rate / a decimal figure — 0,06; an integer of the form (rounded in it) — 1,0; a total of the model — 0,5
            tol = 0.06 if abs(exp) < 1000 and isinstance(exp, float) and exp != int(exp) else 1.0 if isinstance(exp, int) else 0.5
            check(f"6.8!{col}{r} {str(name)[:46].strip()}", v(S68, f"{col}{r}"), exp, tol)
    # the condition of the approval (the leading economist of the branch, 13.12.2026): the revenue per a worker of 2027 is not
    # below the estimate of 2026 — at least REV_EMP_MIN of it; the headcount is the revised one in every form
    check("6.8!J53 темп выручки на 1 работающего к оценке 2026, %", v(S68, "J53"), REV_EMP27, 0.05)
    check(f"6.8!J53 темп выручки на 1 работающего не ниже {REV_EMP_MIN * 100:.0f} % (условие согласования)", 1 if v(S68, "J53") >= REV_EMP_MIN * 100 else 0, 1)
    check("Т13!F57 темп выручки на 1 работающего = 6.8!J53", v(T13, "F57"), REV_EMP27, 0.05)
    check("Т13!G90 численность января 2027 = путь К_ДОПУЩЕНИЯ 2027", v(T13, "G90"), HC_2027[0], 0.05)
    check("Т13!AB90 численность декабря 2027 = путь К_ДОПУЩЕНИЯ 2027", v(T13, "AB90"), HC_2027[-1], 0.05)
    lines.append("--- Жёлтые листы производственной программы против формы сх (пересчёт bp/programme.py)")
    M19, P18, S20, ZAKL, R4Y = ("МОЛОКО 19", "ПРИВЕС 18", "СВОД ПРОИЗВОДСТВО 20", "ЗАГОТОВКА  КОРМОВ КОРМОЕДИНИЦ", "РАСТЕНИЕВОДСТВО 4")
    for label, cell, exp, tol in (("валовый надой 2027, т", "K26", FORM_68[8][1], 0.01), ("удой 2027, кг (надой за вычетом выпойки)", "G26", FORM_68[9][1], 0.05),
                                  ("реализация молока 2027, т", "O26", FORM_68[14][1], 0.01), ("оценка 2026: надой, т", "J26", FORM_68[8][0], 0.01),
                                  ("оценка 2026: удой, кг", "F26", FORM_68[9][0], 0.01)):
        check(f"МОЛОКО 19!{cell} {label}", v(M19, cell), exp, tol)
    for r, col in zip((8, 9, 10, 12, 13, 14, 17, 18, 19, 22, 23, 24), ("C", "D", "F", "H", "J", "L", "N", "P", "R", "T", "V", "X")):
        check(f"МОЛОКО 19!O{r} реализация за месяц = план реализации по видам (физический вес)", v(M19, f"O{r}"),
              round(v("ВЫРУЧКА 2027", f"{col}5")), 0.01)
    for addr, exp, tol in (("X300", 790, 0.01), ("Z300", 7769, 0.01)):  # the daily gain of the form; the gain of the movement of the herd
        check(f"ПРИВЕС 18!{addr}", v(P18, addr), exp, tol)
    for label, cell, exp, tol in (("удой 2027, кг", "D6", FORM_68[9][1], 0.05), ("среднесуточный привес 2027, г", "D7", 790, 0.01),
                                  ("оценка 2026: удой, кг", "C6", 7426, 0.01), ("оценка 2026: привес, г", "C7", 725, 0.01),
                                  ("оценка 2026: привес КРС, г", "C8", 725, 0.01), ("привес 2027 к оценке 2026, % (форма: 108,97)", "E7", 108.97, 0.05),
                                  ("оценка 2026: поголовье на 100 га при 4 434 га", "C13", 86, 0.01),
                                  ("молоко 2027, т", "E22", 9371, 0.01), ("оценка 2026: молоко, т", "D22", 8758, 0.01),
                                  ("оценка 2026: продукция выращивания, т", "D21", fact_value("grow"), 0.01)):
        check(f"СВОД ПРОИЗВОДСТВО 20!{cell} {label}", v(S20, cell), exp, tol)
    check("ЗАГОТОВКА КОРМОВ КОРМОЕДИНИЦ!D10 травяные корма = форма", v(ZAKL, "D10"), FORM_68[35][1], 0.01)
    check("ЗАГОТОВКА КОРМОВ КОРМОЕДИНИЦ!D12 на условную голову = форма", v(ZAKL, "D12"), FORM_68[36][1], 0.06)
    for addr, exp, tol in (("C38", 725, 0.01), ("D38", 292.9, 0.06), ("C67", 725, 0.01), ("H38", 675, 0.01)):
        check(f"РАСТЕНИЕВОДСТВО 4!{addr} кукуруза на силос", v(R4Y, addr), exp, tol)

    for addr in ("F43", "G43", "H43", "I43", "F47", "G47", "H47", "F50", "G50", "H50", "F53", "G53", "H53", "I53",
                 "E38", "F38", "G38", "H38", "E40", "F40", "G40", "H40", "F60", "G60", "H60", "E48"):
        show(f"6.8!{addr}", v(S68, addr))

    lines.append("=== Растениеводство: 11, 23, 13, 16, 17, корма ===")
    crops_row = facts["by_product"]["crops"]["row"]
    check("11!F29 себестоимость 2026 оценка = К_ФАКТ (растениеводство)", v(T11, "F29"), v(FACT, f"G{crops_row}"), 0.01)
    check("11!G29 выручка 2026 оценка без НДС = К_ФАКТ", v(T11, "G29"), v(FACT, f"F{crops_row}"), 0.01)
    check("11!J29 себестоимость 2027 = 7.4!I7", v(T11, "J29"), v(COST74, "I7"), 0.001)
    net = lambda rows: sum((v(REV75, f"G{r}") or 0) * (v(REV75, f"T{r}") or 0) / 1000 for r in rows)
    check("11!K29 выручка 2027 без НДС = количество x цена б/НДС (7.5)", v(T11, "K29"), net(range(8, 17)), 0.01)
    m77_9 = ("F", "G", "H", "J", "K", "L", "N", "O", "P")  # January..September of 7.7 (monthly values)
    sum9 = lambda r: sum(v(PLAN77, f"{c}{r}") or 0 for c in m77_9)
    check("11!L29 прибыль 2027 = 7.7!C48 (прибыль растениеводства за год)", v(T11, "L29"), v(PLAN77, "C48"), 0.05)
    check("11!X29 прибыль за 9 месяцев = сумма месяцев 7.7 (стр. 48)", v(T11, "X29"), sum9(48), 0.1)
    for qi, c11 in enumerate(("O", "S", "W")):  # revenue without VAT, cumulative: quarter columns of 7.5 are summed
        gross = sum(v(REV75, f"{c}7") or 0 for c in Q75[: qi + 1])
        check(f"11!{c11}29 выручка без НДС нарастающим итогом = 7.5 (кварталы с НДС) / 1.1", v(T11, f"{c11}29"), gross / 1.1, 0.6)
        cost = sum(v(COST74, f"{c}7") or 0 for c in Q74[: qi + 1])
        check(f"11!{('N', 'R', 'V')[qi]}29 себестоимость нарастающим итогом = 7.4", v(T11, f"{'NRV'[qi]}29"), cost, 0.001)
        check(f"23!{'NRV'[qi]}13 себестоимость нарастающим итогом = 7.4 (животноводство)", v(T23, f"{'NRV'[qi]}13"),
              sum(v(COST74, f"{c}{x}") or 0 for c in Q74[: qi + 1] for x in (18, 19)), 0.001)
        check(f"23!{'OSW'[qi]}13 выручка без НДС нарастающим итогом = 7.5 (с НДС) / 1.1", v(T23, f"{'OSW'[qi]}13"),
              sum(v(REV75, f"{c}17") or 0 for c in Q75[: qi + 1]) / 1.1, 0.8)
    check("11!J33 счёт 26 за год = 7.7!C45", v(T11, "J33"), v(PLAN77, "C45"), 0.001)
    check("23!K13 выручка 2027 без НДС = количество x цена б/НДС (7.5)", v(T23, "K13"), net((19, 20)), 0.01)
    check("23!L13 прибыль 2027 = 7.7!C49 (прибыль животноводства за год)", v(T23, "L13"), v(PLAN77, "C49"), 0.05)
    check("23!X13 прибыль за 9 месяцев = сумма месяцев 7.7 (стр. 49)", v(T23, "X13"), sum9(49), 0.1)
    check("23!J13 себестоимость 2027 = 7.4!I17", v(T23, "J13"), v(COST74, "I17"), 0.001)
    check("23!F13 себестоимость 2026 оценка = К_ФАКТ (молоко + мясо)", v(T23, "F13"),
          v(FACT, f"G{facts['by_product']['milk']['row']}") + v(FACT, f"G{facts['by_product']['meat']['row']}"), 0.01)
    for addr, exp, tol in ((f"{T13C}!D9", 900, 0.01), (f"{T13C}!G9", 4895, 0.01), (f"{T13C}!D43", 3595, 0.01),
                           (f"{T13C}!I11", v(VP, "K15"), 0.2), (f"{T13C}!I13", v(VP, "K16"), 0.2), (f"{T13C}!I21", v(VP, "K20"), 0.2),
                           (f"{T13C}!I22", v(VP, "K19"), 0.2), (f"{T13C}!I24", v(VP, "K30"), 0.2), (f"{T13C}!I33", v(VP, "K26"), 0.2),
                           (f"{T13C}!I39", v(VP, "K33"), 0.2), (f"{T13C}!I50", v(VP, "K25"), 0.2)):
        check(f"13!{addr.split('!')[1]} валовая продукция культуры = ВП2026", v(*addr.split("!")), exp, tol)
    for addr in (f"{BAL}!F35", f"{BAL}!F36"):
        failures += 0 if v(*addr.split("!")) == "OK" else 1
        lines.append(f"{'OK  ' if v(*addr.split('!')) == 'OK' else 'FAIL'} 17!{addr.split('!')[1]} контроль баланса продукции: {v(*addr.split('!'))}")
    for addr in (f"{FEED}!F5", f"{FEED}!F21", f"{FEED}!E46", f"{NZP}!D22", f"{MTZ12}!J22", f"{T13C}!J55", f"{RECIPE}!D38", f"{RECIPE}!J38"):
        failures += 0 if isinstance(v(*addr.split("!")), (int, float)) else 1
        lines.append(f"{'OK  ' if isinstance(v(*addr.split('!')), (int, float)) else 'FAIL'} {addr} = {v(*addr.split('!'))}")

    lines.append("=== Животноводство: 25, 26, МТЗ 24 ===")
    check("25!W9 себестоимость молока = 7.4!I18 (таблица 7.4)", v(C25, "W9"), v(COST74, "I18"), 0.001)
    check("25!U9 надой молока = 6.8!E8 (форма сх)", v(C25, "U9"), v(S68, "E8"), 0.001)
    check("25!X9 себестоимость 1 т молока = W9 / U9 x 1000", v(C25, "X9"), v(C25, "W9") / v(C25, "U9") * 1000, 0.5)
    check("25!C17 всего затрат = сумма элементов E..M (округление элементов)", v(C25, "C17"), sum(v(C25, f"{c}17") or 0 for c in "EFGHIJKLM"), 0.5)
    check("25!C17 = продукция за вычетом побочной (W17) + побочная (P17)", v(C25, "C17"), v(C25, "W17") + v(C25, "P17"), 0.05)
    check("25!W11 приплод = 10 % к 90 % молока", v(C25, "W11"), v(C25, "W9") / 9, 0.05)
    check("25!D10 материальные затраты = МТЗ 24!J21", v(C25, "D10"), v(MTZ24, "J21"), 0.001)
    check("25!G10 корма = МТЗ 24!J8", v(C25, "G10"), v(MTZ24, "J8"), 0.001)
    check("25!G28+G29 корма до приведения = E15 + E31 листа кормов", v(C25, "G28") + v(C25, "G29"), v(FEED, "E15") + v(FEED, "E31"), 0.001)
    check("корма!E46 итого = коровы + молодняк (с солью и мелом)", v(FEED, "E46"), v(FEED, "E15") + v(FEED, "E31"), 0.001)
    check("корма!F28 молоко на выпойку = 25!X9", v(FEED, "F28"), v(C25, "X9"), 0.001)
    check("26!E25 себестоимость 1 т живого веса = 7.4!H19 (таблица 7.4), руб.", v(W26, "E25"), v(COST74, "H19"), 1.0)
    check("26!E21 стоимость проданного скота = 7.4!I19", v(W26, "E21"), v(COST74, "I19"), 0.3)
    check("26!D21 продано живого веса = 7.5!G20", v(W26, "D21"), v(REV75, "G20"), 0.05)
    check("26!E13 прирост = 25!W12", v(W26, "E13"), v(C25, "W12"), 0.001)
    check("26!E24 остаток = приход с остатком − перевод − продажа", v(W26, "E24"), v(W26, "E18") - v(W26, "E20") - v(W26, "E21"), 0.05)
    check("26!D24 остаток живого веса = расход по головам (баланс веса)", v(W26, "D24"), v(W26, "D18") - v(W26, "D20") - v(W26, "D21"), 0.05)
    check("26!C24 остаток голов на конец года положителен", v(W26, "C24") > 0, True, 0)
    check("МТЗ 24!J14 нефтепродукты = дизель + биотопливо + бензин + смазочные", v(MTZ24, "J14"),
          sum(v(MTZ24, f"J{r}") for r in (15, 16, 17, 18)), 0.02)
    check("МТЗ 24!J21 итого = сумма строк", v(MTZ24, "J21"), sum(v(MTZ24, f"J{r}") for r in (8, 9, 10, 14, 19, 20)), 0.001)
    check("МТЗ 24!J24 с НДС = J21 + J23", v(MTZ24, "J24"), v(MTZ24, "J21") + v(MTZ24, "J23"), 0.001)
    for addr in (f"{W26}!E30", f"{W26}!E31"):
        flag(f"26!{addr.split('!')[1]} контроль листа: {v(*addr.split('!'))}", v(*addr.split("!")))
    for addr in ("X9", "X11", "X12", "W12", "R12", "R13", "Y9", "Y11", "Y12"):
        show(f"25!{addr} ({wb[C25][f'S{addr[1:]}'].value})", v(C25, addr))
    show("26!E32 контроль против ПОГОЛОВЬЕ 16", v(W26, "E32"))
    for addr in ("C9", "D9", "E9", "E14", "E18", "E19", "E20", "E21", "E24"):
        show(f"26!{addr} ({wb[W26][f'B{addr[1:]}'].value})", v(W26, addr))

    lines.append("=== Корма: ТАБЛИЦА 28, ТАБЛИЦА 29 ===")
    milk26, gain26 = v(FACT, f"C{facts['row']['milk_prod']}"), v(FACT, f"C{facts['row']['gain']}")
    check("28!C6 расход на молоко 2026 = удельный расход × надой оценки 2026", v(T28, "C6"), v(T28, "D6") * milk26, 0.01)
    check("28!C7 расход на привес 2026 = удельный расход × привес оценки 2026", v(T28, "C7"), v(T28, "D7") * gain26, 0.01)
    check("28!F6 расход на молоко 2027 = расчёт потребности (коровы)", v(T28, "F6"), v(FEED, "C16"), 0.01)
    check("28!F7 расход на привес 2027 = расчёт потребности (молодняк)", v(T28, "F7"), v(FEED, "C32"), 0.01)
    check("28!G6 темп расхода на 1 т молока = E6 / D6", v(T28, "G6"), round(v(T28, "E6") / v(T28, "D6") * 100, 1), 0.05)
    check("28!G7 темп расхода на 1 т привеса = E7 / D7", v(T28, "G7"), round(v(T28, "E7") / v(T28, "D7") * 100, 1), 0.05)
    check("29!D21 итого потребности в к. е. = расчёт потребности", v(T29, "D21"), v(FEED, "C46"), 0.01)
    check("29!F14 сено: заготовка + покупка = потребность − запас", v(T29, "F14"), v(T29, "C14") - v(T29, "E14"), 0.01)
    check("29!E15+F15 сенаж: запас + заготовка и покупка = баланс продукции", v(T29, "E15") + v(T29, "F15"),
          sum(v(BAL, f"{c}25") for c in "CDE"), 0.01)
    empty("29: каждый корм обеспечен, остаток на конец года не отрицательный",
          [f"обеспеченность строки {r}: {v(T29, f'J{r}')}" for r in (6, 7, 9, 10, 13, 14, 15, 16, 19) if v(T29, f"J{r}") != 100]
          + [f"остаток L{r}: {v(T29, f'L{r}')}" for r in (6, 7, 9, 10, 11, 13, 14, 15, 16, 19)
             if isinstance(v(T29, f"L{r}"), (int, float)) and v(T29, f"L{r}") < -0.001])
    show("28: расход кормов на 1 т привеса 2027 / 2026, %", v(T28, "G7"))

    mz = reg.get("mz")
    if mz:
        K, R, first, total = mz["calc"], mz["rest"], 6, 20
        lines.append("=== Материальные затраты по статьям в разрезе месяцев ===")
        check("К_МЗ: январь–октябрь 2026 — фактические суммы примера, ВСЕГО", sum(v(K, f"L{r}") for r in range(first, total)), 23006, 0.5)
        check("К_МЗ: итог статей 2026 − ТАБЛИЦА 13, стр. 42.5 (должно быть 0)", v(K, f"Y{R + 1}"), 0, 0.5)
        check("К_МЗ: итог статей 2027 − ТАБЛИЦА 13, стр. 42.5 (должно быть 0)", v(K, f"AC{R + 1}"), 0, 0.05)
        empty("К_МЗ: сумма месяцев 2027 равна году по каждой статье",
              [f"{wb[K][f'B{r}'].value}: {v(K, f'AP{r}')}" for r in range(first, total) if abs(v(K, f"AP{r}")) > 0.5])
        check("К_МЗ: оплата труда 2026 (факт + остаток) = ТАБЛИЦА 13", v(K, f"Y{mz['elements']['labor']}"), v(T13, "D81"), 0.1)
        check("К_МЗ: отчисления 2026 (факт + остаток) = ТАБЛИЦА 13", v(K, f"Y{mz['elements']['contrib']}"), v(T13, "D82"), 0.1)
        check("К_МЗ: прочие 2026 (факт + остаток) = ТАБЛИЦА 13", sum(v(K, f"Y{mz['elements'][k]}") for k in
              ("mz_insurance", "mz_other_services", "mz_travel", "mz_other")), v(T13, "D83"), 0.1)
        check("ТАБЛИЦА 13: материальные затраты по месяцам = сумме статей (год)", sum(v(T13, f"{c}84") for c in TMV), v(T13, "E84"), 0.6)
        check("ТАБЛИЦА 13: материальные затраты за январь = К_МЗ", v(T13, f"{TMV[0]}84"), v(K, f"AD{total}"), 0.05)
        show("К_МЗ: амортизация 2026 по данным учёта (январь–октябрь факт + ноябрь–декабрь)", v(K, f"Y{mz['elements']['mz_depr']}"))
        show("К_МЗ: амортизация 2026 по ТАБЛИЦА 13 (план)", v(T13, "D80"))
        show("К_МЗ: коэффициент приведения статей к итогу ТАБЛИЦА 13", v(K, f"AB{R}"))
        mz_table, zt = mz["sheets"]
        c26, c27 = "AJ", "AK"  # «Январь-декабрь» of the tables: 2026 and 2027
        check("МАТЗАТРАТЫ: ВСЕГО 2026 (январь–декабрь) = ТАБЛИЦА 13, стр. 42.5", v(mz_table, f"{c26}{mz['mz_total']}"), v(T13, "D84"), 0.6)
        check("МАТЗАТРАТЫ: ВСЕГО 2027 (январь–декабрь) = ТАБЛИЦА 13, стр. 42.5", v(mz_table, f"{c27}{mz['mz_total']}"), v(T13, "E84"), 0.6)
        check("ЗАТРАТЫ: ВСЕГО затрат 2027 = ТАБЛИЦА 13, стр. 42", v(zt, f"{c27}{mz['zt_total']}"), v(T13, "E79"), 1.0)
        show("ЗАТРАТЫ: ВСЕГО затрат 2026 по данным учёта (фактическая амортизация выше плана)", v(zt, f"{c26}{mz['zt_total']}"))
        for r in range(first, total):
            show(f"статья {wb[K][f'B{r}'].value}: 2026 → 2027, темп", f"{v(K, f'Y{r}'):.1f} → {v(K, f'AC{r}'):.1f}")

    lines.append("=== Денежный бюджет: К_ЗАКУПКИ 2027, баланс доходов и расходов помес, Баланс ===")
    purch, cr, forms = reg["purch"], reg["cash_rows"], reg["forms"]
    all_, inv, first, last = purch["rows"]["all"], purch["rows"]["eng_inv"], purch["first"], purch["last"]
    x = lambda key: v(CASH_M, f"X{cr[key]}")
    check("закупки: итог по позициям плана, тыс. руб.", v(PURCH, f"G{all_}") / 1000, 8614.7, 0.1)
    check("закупки: итог = сумма позиций", v(PURCH, f"G{all_}"), sum(v(PURCH, f"G{r}") for r in range(first, last + 1)), 0.5)
    check("закупки: сумма месяцев = год (текущая деятельность)",
          sum(v(PURCH, f"{c}{all_}") - v(PURCH, f"{c}{inv}") for c in "HIJKLMNOPQRS"), (v(PURCH, f"G{all_}") - v(PURCH, f"G{inv}")) / 1000, 0.5)
    check("доходы 2027 = выручка + дотации + субсидия на лизинг + прочие", x("income"),
          sum(x(k) for k in ("revenue", "loans", "subsidy", "lease_sub", "other_inc")), 0.01)
    check("выручка 2027 = ПРИБЫЛЬ 54", x("revenue"), v("ПРИБЫЛЬ 54", "E6"), 0.05)
    check("дотации = ПРИБЫЛЬ 54 (доначислены до чистой прибыли)", x("subsidy"), v("ПРИБЫЛЬ 54", "E14"), 0.05)
    check("субсидия на лизинг = ПРИБЫЛЬ 54", x("lease_sub"), v("ПРИБЫЛЬ 54", "E18"), 0.05)
    check("оплата труда с отчислениями = ТАБЛИЦА 13", x("payroll"), v(T13, "E81") + v(T13, "E82"), 0.05)
    check("закупки текущей деятельности = план закупок − оборудование", x("purch"), (v(PURCH, f"G{all_}") - v(PURCH, f"G{inv}")) / 1000, 0.05)
    check("смета = ПРИБЫЛЬ 54", x("smeta"), v("ПРИБЫЛЬ 54", "E13"), 0.05)
    check("лизинговые платежи = ПРИБЫЛЬ 54", x("lease"), v("ПРИБЫЛЬ 54", "E19"), 0.05)
    check("расходы 2027 = сумма статей", x("expense"),
          sum(x(k) for k in ("payroll", "purch", "fuel", "energy", "services", "smeta", "lease", "interest", "principal")), 0.01)
    check("баланс = доходы − расходы", x("net"), x("income") - x("expense"), 0.01)
    check("остаток на конец года = остаток на начало + баланс", x("cash"), v(ASM, f"C{asm['cash_start']}") + x("net"), 0.05)
    check("остаток денежных средств на начало 2027 г. = 88,6", v(CASH_M, f"D{cr['cash0']}"), 88.6, 0.001)
    check("нарастающий итог за декабрь = год (баланс)", v(CASH_M, f"U{cr['net_c']}"), x("net"), 0.01)
    check("нарастающий итог за декабрь = год (доходы)", v(CASH_M, f"U{cr['revenue_c']}"), x("revenue"), 0.01)
    bl, arts = reg["balance"], purch["articles"]
    purchase_keys = ("feed", "vet", "fert", "prot", "seeds", "spares", "inventory", "workwear", "stationery")
    for col in "DEFGH":  # the money of УП «МИНГАЗ» covers the deficit: the balance is zero at the end of every period
        check(f"Баланс (вёрстка исходника): баланс {col}59 = 0", v(CASH_Y, f"{col}{bl['net']}"), 0, 0.01)
    check("Баланс: доходы 2027 = помесячный лист + средства УП «МИНГАЗ»", v(CASH_Y, "E6"), x("income") + v(CASH_Y, f"E{bl['mingaz_in']}"), 0.01)
    check("Баланс: расходы 2027 = помесячный лист + возврат средств УП", v(CASH_Y, f"E{bl['expense']}"), x("expense") + v(CASH_Y, f"E{bl['mingaz_out']}"), 0.01)
    cum9 = lambda key: sum(v(CASH_M, f"{c}{cr[key]}") for c in "FJN")
    check("Баланс: доходы за 9 месяцев = помесячный лист + средства УП", v(CASH_Y, "H6"), cum9("income") + v(CASH_Y, f"H{bl['mingaz_in']}"), 0.01)
    check("Баланс: расходы за 9 месяцев = помесячный лист + возврат средств УП", v(CASH_Y, f"H{bl['expense']}"), cum9("expense") + v(CASH_Y, f"H{bl['mingaz_out']}"), 0.01)
    check("Баланс: статьи закупок 2027 = закупки помесячного листа", sum(v(CASH_Y, f"E{bl[k]}") for k in purchase_keys)
          + v(CASH_Y, f"E{bl['other']}") - x("smeta") - x("lease"), x("purch"), 0.05)
    check("Баланс: доходы 2026 = помесячный лист + средства УП", v(CASH_Y, "D6"), v(CASH_M, f"C{cr['income']}") + v(CASH_Y, f"D{bl['mingaz_in']}"), 0.01)
    check("Баланс: расходы 2026 = помесячный лист", v(CASH_Y, f"D{bl['expense']}"), v(CASH_M, f"C{cr['expense']}"), 0.01)
    plan26 = v(ZAK_CMP, "B14") / 1000  # the purchases of 2026: the approved plan, 10 712.7 thousand roubles
    check("Закупки 2026 (помесячный лист) = план закупок 2026 (лист «ПЛАН ЗАКУПОК 2027 к 2026»)", v(CASH_M, f"C{cr['purch']}"),
          plan26, 0.05)
    check("Баланс: статьи закупок 2026 = план закупок 2026", sum(v(CASH_Y, f"D{bl[k]}") for k in purchase_keys)
          + v(CASH_Y, f"D{bl['other']}") - v(CASH_M, f"C{cr['smeta']}") - v(CASH_M, f"C{cr['lease']}"), plan26, 0.05)
    check("Баланс: растениеводство 2027 (по культурам) = 7.5", v(CASH_Y, f"E{bl['crops']}"), v(REV75, "U7"), 0.05)
    check("Баланс: растениеводство 2026 (по культурам) = 7.5", v(CASH_Y, f"D{bl['crops']}"), v(REV75, "F7"), 0.6)
    show("Баланс: средства УП «МИНГАЗ», полученные за 2027 г. (доход)", v(CASH_Y, f"E{bl['mingaz_in']}"))
    show("Баланс: возврат средств УП «МИНГАЗ» за 2027 г. (расход)", v(CASH_Y, f"E{bl['mingaz_out']}"))
    check("выручка 2026 = оценка 16 387", v(CASH_M, f"C{cr['revenue']}"), 16387, 0.05)
    show("баланс 2027 (доходы − расходы), тыс. руб.", x("net"))
    show("пиковая потребность в средствах УП «МИНГАЗ» (месяц)", max(v(CASH_M, f"{c}{cr['need']}") for c in "GHIKLMOPQRSTU"))
    show("баланс 2027 без доначисленных дотаций, тыс. руб.", x("net_nosub"))
    show("доходы 2026 (оценка), тыс. руб.", v(CASH_M, f"C{cr['income']}"))
    show("расходы 2026 (оценка), тыс. руб.", v(CASH_M, f"C{cr['expense']}"))

    lines.append("=== 51–55, 47–49, Зар плата ===")
    f51, f52, f53, f55, f49, zp = forms["51"], forms["52"], forms["53"], forms["55"], forms["49"], forms["zp"]
    check("51: затраты всего 2027 = ТАБЛИЦА 13", v(F51, f"E{f51['total']}"), v(T13, "E79"), 0.05)
    check("51: затраты всего 2026 = ТАБЛИЦА 13", v(F51, f"D{f51['total']}"), v(T13, "D79"), 0.05)
    check("51: материальные затраты = сумма видов + остаток 1.1.1", v(F51, f"E{f51['mz']}"),
          sum(v(F51, f"E{r}") for r in f51["kinds"]) + v(F51, f"E{f51['rest']}"), 0.05)
    check("51: остаток 1.1.1 неотрицателен по периодам", 1 if min(v(F51, f"{c}{f51['rest']}") for c in "EGHIJ") >= 0 else 0, 1)
    check("51: I полугодие остатка = ТАБЛИЦА 13 (Q) − виды", v(F51, f"H{f51['rest']}"), v(T13, "Q84") - sum(v(F51, f"H{r}") for r in f51["kinds"]), 0.05)
    check("51: корма покупные + своей выработки = МТЗ 24 (корма)", v(F51, f"E{f51['feeds']}") + v(F51, f"E{f51['own_feed']}"), v(MTZ24, "J8"), 0.2)
    check("51: переменные + постоянные издержки = всего", v(F51, f"E{f51['var']}") + v(F51, f"E{f51['fixed']}"), v(F51, f"E{f51['total']}"), 0.05)
    check("52: добавленная стоимость 2027 = ТАБЛИЦА 13", v(F52, f"H{f52['va']}"), v(T13, "E63"), 0.05)
    check("52: добавленная стоимость 2026 = оценка", v(F52, f"L{f52['va']}"), v(T13, "D63"), 0.05)
    check("52: I полугодие 2027 = ТАБЛИЦА 13 (Q)", v(F52, f"F{f52['va']}"), v(T13, "Q63"), 0.05)
    check("52: численность 2027 = ТАБЛИЦА 13", v(F52, f"H{f52['hc']}"), v(T13, "E90"), 0.05)
    check("52: ДС на работающего 2027 = ТАБЛИЦА 13", v(F52, f"H{f52['va_emp']}"), v(T13, "E64"), 0.05)
    check("52: ДС на работающего 2026 = оценка", v(F52, f"L{f52['va_emp']}"), v(T13, "D64"), 0.05)
    check("53: амортизация 2027 = ТАБЛИЦА 13", v(F53, f"E{f53['dep']}"), v(T13, "E80"), 0.05)
    check("53: инвестиции 2027 = план инвестиций (12 412)", v(F53, f"E{f53['inv']}"), 12412, 0.05)
    check("55: НДС начисленный 2027 = ПРИБЫЛЬ 54", v(F55, f"F{f55['accrued']}"), v("ПРИБЫЛЬ 54", "E7"), 0.05)
    check("55: НДС к вычету = материалы + основные средства", v(F55, f"F{f55['credit']}"),
          v(F55, f"F{f55['materials']}") + v(F55, f"F{f55['capex']}"), 0.05)
    check("55: НДС к вычету по материалам = 1/6 плана закупок текущей деятельности", v(F55, f"F{f55['materials']}"),
          (v(PURCH, f"G{all_}") - v(PURCH, f"G{inv}")) / 6000, 0.05)
    check("55: НДС к уплате = начисленный − вычет", v(F55, f"F{f55['vat']}"), v(F55, f"F{f55['accrued']}") - v(F55, f"F{f55['credit']}"), 0.05)
    check("55: отчисления в ФСЗН 2027 = ТАБЛИЦА 13", v(F55, f"F{f55['soc']}"), v(T13, "E82"), 0.05)
    check("55: всего = из выручки + из прибыли + на себестоимость", v(F55, f"F{f55['total']}"),
          v(F55, f"F{f55['vat']}") + v(F55, f"F{f55['profit']}") + v(F55, f"F{f55['soc']}"), 0.05)
    check("49: итог 2027 = зоотехническая + инженерная службы", v(F49, f"F{f49['total']}"), v(F49, f"F{f49['livestock']}") + v(F49, f"F{f49['engineering']}"), 0.01)
    check("49: итог 2026 = бюджет 2026 (запчасти и ремонтные материалы)", v(F49, f"E{f49['total']}"), v(CASH_26, "D63"), 0.01)
    for name, sheet in (("47", F47), ("48", F48)):
        check(f"{name}: приобретение = прицеп-скотовоз 500 + инструмент плана закупок", v(sheet, f"F{forms[name]['total']}"),
              500 + v(PURCH, f"G{inv}") / 1000, 0.05)
    check("Зар плата: ФОТ 2027 = ТАБЛИЦА 13", v(ZP, f"D{zp['fund_all']}"), v(T13, "E81"), 0.05)
    check("Зар плата: отчисления 2027 = ТАБЛИЦА 13", v(ZP, f"D{zp['contrib']}"), v(T13, "E82"), 0.05)
    check("Зар плата: среднемесячная ЗП 2027 = 3 264 (форма сх)", v(ZP, f"D{zp['wage']}"), 3264.0, 0.5)
    check("Зар плата: среднемесячная ЗП I квартал = цель 3 050", v(ZP, f"F{zp['wage']}"), 3050.0, 0.5)
    check("Зар плата: численность 2027 = ТАБЛИЦА 13", v(ZP, f"D{zp['hc']}"), v(T13, "E90"), 0.05)
    check("Зар плата: выручка на работающего = ТАБЛИЦА 13", v(ZP, f"D{zp['rev_emp']}"), v(T13, "E57"), 0.05)
    check("Зар плата: ДС на работающего = ТАБЛИЦА 13", v(ZP, f"D{zp['va_emp']}"), v(T13, "E64"), 0.05)
    check("Зар плата: I полугодие ДС на работающего = ТАБЛИЦА 13 (Q)", v(ZP, f"V{zp['va_emp']}"), v(T13, "Q64"), 0.05)
    d = forms["dbst"]
    check("ДБ-ст: выручка 2027 = ТАБЛИЦА 13", v(DBST, f"X{d['rev']}"), v(T13, "E55"), 0.05)
    check("ДБ-ст: себестоимость 2027 = ТАБЛИЦА 13", v(DBST, f"X{d['cost']}"), v(T13, "E60"), 0.05)
    check("ДБ-ст: элементы себестоимости в сумме = себестоимость", sum(v(DBST, f"X{d[k]}") for k in ("mz_s", "labor_s", "soc_s", "depr_s")),
          v(DBST, f"X{d['cost']}"), 0.1)
    check("ДБ-ст: чистая прибыль 2027 = ПРИБЫЛЬ 54", v(DBST, f"X{d['net']}"), v("ПРИБЫЛЬ 54", "E25"), 0.5)
    check("ДБ-ст: чистая прибыль I квартал = ТАБЛИЦА 13 (K76)", v(DBST, f"F{d['net']}"), v(T13, "K76"), 0.5)
    check("ДБ-ст: чистая прибыль I полугодие = ТАБЛИЦА 13 (Q76)", v(DBST, f"V{d['net']}"), v(T13, "Q76"), 0.5)
    check("ДБ-ст: чистая прибыль 2026 = 94 (оценка)", v(DBST, f"C{d['net']}"), 94, 0.01)
    check("ДБ-ст: затраты на производство 2027 = ТАБЛИЦА 13", v(DBST, f"X{d['cost_all']}"), v(T13, "E79"), 0.05)
    check("ДБ-ст: ДС на работающего = ТАБЛИЦА 13", v(DBST, f"X{d['va_emp']}"), v(T13, "E64"), 0.05)
    check("баланс д и р помес 2026: дотации за 2026 = 483,6 (план)", v(CASH_26, "D47"), 483.6, 0.01)
    check("баланс д и р помес 2026: доходы = расходы (план сведён)", v(CASH_26, "D51"), v(CASH_26, "D53"), 0.01)
    show("55: НДС к уплате (возврату) 2027, тыс. руб.", v(F55, f"F{f55['vat']}"))
    show("51: материальные затраты, не раскрытые техкартами (1.1.1), 2027", v(F51, f"E{f51['rest']}"))

    lines.append("=== Колонки темпа роста и ОБОСНОВАНИЕ ТЕМПОВ ===")
    for label, value, expected, tol in (
            ("54!I6 темп выручки", v("ПРИБЫЛЬ 54", "I6"), 108.5, 0.05), ("54!I11 темп прибыли от реализации", v("ПРИБЫЛЬ 54", "I11"), 148.1, 0.05),
            ("54!I25 темп чистой прибыли", v("ПРИБЫЛЬ 54", "I25"), 323.4, 0.05), ("54!I31 рентабельность продаж, п.п.", v("ПРИБЫЛЬ 54", "I31"), 0.8, 0.05),
            ("37!I7 темп численности", v(TRUD, "I7"), HC27_GROWTH, 0.05), ("37!I27 темп заработной платы", v(TRUD, "I27"), 109.8, 0.05),
            ("37!I15 доля АУП, п.п.", v(TRUD, "I15"), AUP_SHARE_CHANGE, 0.05), ("7.4!E19 себестоимость 1 т мяса 2026 = затраты / тонны, руб.", v(COST74, "E19"), v(COST74, "F19") / v(COST74, "D19") * 1000, 0.5),
            ("6.8!J49 рентабельность, п.п.", v(S68, "J49"), 1.0, 0.05),
            ("7.7!D49 темп прибыли животноводства", v(PLAN77, "D49"), round(v(PLAN77, "C49") / v(PLAN77, "B49") * 100, 1), 0.05),
            ("Т13!F22 темп площади зерновых и зернобобовых", v(T13, "F22"), 107.1, 0.05),
            ("25!Y9 темп себестоимости 1 т молока, % = 7.4!H18 / E18", v(C25, "Y9"), round(v(COST74, "H18") / v(COST74, "E18") * 100, 1), 0.05),
            ("25!Y12 темп себестоимости 1 т привеса, % = 7.4!H19 / E19", v(C25, "Y12"), round(v(COST74, "H19") / v(COST74, "E19") * 100, 1), 0.05),
            ("ДБ-ст: рентабельность продаж 2026 (54!D31)", v(DBST, f"C{d['ros_sales']}"), v("ПРИБЫЛЬ 54", "D31"), 0.001),
            ("ДБ-ст: рентабельность продаж 2027 (54!E31)", v(DBST, f"X{d['ros_sales']}"), v("ПРИБЫЛЬ 54", "E31"), 0.001),
            ("ДБ-ст: объём производства = ТАБЛИЦА 13 (действующие цены)", v(DBST, f"E{d['vp']}"), v(T13, "F45"), 0.05)):
        check(label, value, expected, tol)
    for name in (MTZ12, MTZ24):
        numeric = [c.coordinate for row in wb[name].iter_rows(min_col=11, max_col=11, min_row=7, max_row=30) for c in row
                   if isinstance(c.value, (int, float))]
        empty(f"{name[-2:]}: колонка K — темп к оценке 2026 не рассчитывается («х»)", numeric)

    just = reg["just"]
    jw, jrows = wb[just["sheet"]], just["rows"]
    num = lambda x: isinstance(x, (int, float)) and not isinstance(x, bool)
    is_err = lambda x: isinstance(x, str) and any(x.startswith(e) for e in ERRORS)
    unmapped, differs, faults, no_text, big = [], [], [], [], set()
    for src in just["sources"]:  # every growth cell of the forms: registered, equal to the growth of its row, explained when >= 103 %
        form, col = wb[src["form"]], src["col"]
        amap = {int(r): k for r, k in src["map"].items()}
        for r in sorted(src["rows"]):
            x = form[f"{col}{r}"].value
            if not num(x) or r in src["diff"]:
                continue
            key = amap.get(r)
            if key is None:
                unmapped.append(f"{src['short']}!{col}{r} = {x:.1f}")
                continue
            own = jw[f"F{jrows[key]}"].value
            if own == "х" and x == 0:  # a fall to zero from a non-positive base: the form shows 0.0 %, the sheet does not calculate it
                continue
            if not num(own) or abs(own - x) > 0.11:
                item = f"{src['short']}!{col}{r} = {x:.1f}, в строке «{key}» {own}"
                if (src["form"], r) in KNOWN:
                    faults.append((item, KNOWN[(src["form"], r)]))
                    continue
                differs.append(item)
            if x >= 103:
                big.add(key)
                text = jw[f"J{jrows[key]}"].value
                if not (isinstance(text, str) and text.strip()) or is_err(text):
                    no_text.append(f"{src['short']}!{col}{r} → {key}")
    empty("реестр: каждая ячейка темпа форм включена в реестр", unmapped)
    empty("реестр: темп формы = темп строки обоснования (допуск 0,1)", differs)
    empty("обоснование: каждый темп ≥ 103 % имеет текст", no_text)
    for item, reason in faults:  # defects of the approved (yellow) sheets: reported, not corrected
        lines.append(f"ИЗВ. {item} — {reason}")
    flagged = {e["key"] for e, it in zip(just["registry"], just["blocks"][-1]["items"]) if jw[f"G{it['row']}"].value == "+"}
    empty("реестр: флаг «≥ 103 %» стоит ровно у строк с таким темпом в формах",
          [f"{k}: {'флаг без темпа' if k in flagged else 'темп без флага'}" for k in sorted(big ^ flagged)])
    lines.append(f"     реестр: строк {len(just['registry'])}, источников {len(just['sources'])}, с темпом ≥ 103 %: {len(big)}")

    values = Values(wb, just["sheet"], jrows, just["named"])
    us = lambda s: re.sub(r"\d+(?:\u00a0\d{3})*(?:,\d+)?", lambda m: m.group(0).replace(",", ".").replace(NBSP, ","), s)
    parity = []
    for b in just["blocks"]:
        for it in b["items"]:
            template = it.get("text")
            if not template or template.startswith("="):
                continue
            pattern, mine, number = "^", [], False
            for i, part in enumerate(PH.split(template)):  # the literals of the template are fixed, the numbers are captured
                if i % 2 == 0:
                    pattern, number = pattern + re.escape(part), False
                elif number:
                    mine[-1] += render_text("{" + part + "}", values)
                else:
                    pattern, number = pattern + "([-+\\d.,%\\u00a0 ]*)", True
                    mine.append(render_text("{" + part + "}", values))
            cell = jw[f"{'J' if it['kind'] == 'row' else 'B'}{it['row']}"].value
            found = re.fullmatch(pattern + "$", cell) if isinstance(cell, str) else None
            if found is None or [us(x) for x in mine] != list(found.groups()):
                parity.append(f"строка {it['row']} ({it['key'] or it['kind']}): лист «{cell}» ≠ python «{render_text(template, values)}»")
    empty("обоснование: текст листа (Excel) = текст документа (python); расхождений", parity)

    lines.append("=== Ошибки в пересобранных листах ===")
    n_err = 0
    for name in BUILT:
        ws = wb[name]
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and any(c.value.startswith(e) for e in ERRORS):
                    n_err += 1
                    if n_err <= 20:
                        lines.append(f"FAIL {name}!{c.coordinate} = {c.value}")
    lines.append(f"всего ячеек с ошибками: {n_err}")
    failures += n_err

    lines.append(f"\nИТОГО: {'ВСЕ КОНТРОЛИ ПРОЙДЕНЫ' if failures == 0 else f'ОШИБОК: {failures}'}")
    open(out, "w", encoding="utf-8").write("\n".join(lines))
    print(lines[-1])
    sys.exit(1 if failures else 0)


if __name__ == "__main__":
    main()
