"""Check control figures of the recalculated build against the targets.

usage: python -I scripts/bp/verify.py work/build_recalc.xlsx work/build.registry.json work/verify_report.txt
"""
import json
import sys

from openpyxl import load_workbook

sys.stdout.reconfigure(encoding="utf-8")

ERRORS = ("#DIV/0!", "#REF!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!", "Err:")

REV75, COST74, FIN76, PLAN77 = "ВЫРУЧКА ТОВАРН 7.5", "СЕБЕСТ ТОВАРНОЙ 7.4", "ФИН ПЛАН 7.6", "ПЛАН РЕАЛИЗ 7.7"
ASM, FACT = "К_ДОПУЩЕНИЯ 2027", "К_ФАКТ 2026"
Q74, Q75 = ("M", "Q", "U"), ("Y", "AC", "AG")  # quarter columns of 7.4 / 7.5 (values of the quarter itself)
T11, T23, T13C = "РЕАЛИЗАЦИЯ РАСТЕНИЕВОДСТВА 11", "ПРОГРАММА РЕАЛИЗАЦИИ ЖИВОТН. 23", "ПРОИЗВОДСТВО И СБСТ РАСТЕН. 13"
NZP, VSP, BAL, FEED, RECIPE = ("НЕЗАВЕРШЕННОЕ ПРОИЗВОДСТВО 16", "ВСПОМОГАТЕЛЬНОЕ РАСТЕНИЕВОДСТВО", "БАЛАНС ПРОДУКЦИИ РАСТЕН. 17",
                               "РАСЧЕТ ПОТРЕБНОСТИ В КОРМАХ", "рецепт комбикорма")
MTZ12, MTZ24 = "РАСЧЕТ МТЗ + ДОРАБОТКА 12", "РАСЧЕТ МТЗ растениеводство 24"
C25, W26 = "СЕБЕСТОИМОСТЬ ЖИВОТНОВОДСТВА 25", "ЖИВОЙ ВЕС 26"
BUILT = (REV75, COST74, FIN76, PLAN77, ASM, FACT, "ВЫРУЧКА 2027", "СЕБЕСТОИМОСТЬ 2027", "ПРИБЫЛЬ ОТ РЕАЛИЗАЦИИ 2027",
         "ПРИБЫЛЬ 54", "ТРУД 37", "ПЛАН ПО ЗП", "ОСНОВНЫЕ ПОКАЗАТЕЛИ 6.8", "ТАБЛИЦА 13", "ВП2026",
         T11, T23, T13C, NZP, VSP, BAL, FEED, RECIPE, MTZ12, MTZ24, C25, W26)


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

    lines.append("=== 7.5 Выручка ===")
    for addr, name, exp in (("U8", "пшеница", 900 * 450 * 1.1 / 1000), ("U10", "тритикале", 675 * 320 * 1.1 / 1000),
                            ("U13", "соя", 340 * 1150 * 1.1 / 1000), ("U15", "рапс", 1986.336), ("U19", "молоко", 11378.485),
                            ("U20", "мясо", 2846.42), ("U25", "работы и услуги", 7.68), ("U7", "растениеводство", 3099.62),
                            ("U17", "животноводство", 14224.9), ("U23", "прочее", 7.68)):
        check(f"7.5!{addr} {name}", v(REV75, addr), exp, 0.15)
    check("7.5!U29 выручка итого (контроль 17 332)", v(REV75, "U29"), 17332.2, 0.1)
    check("7.5!U33 отклонение от калькулятора (допуск 0,1)", v(REV75, "U33"), 0.0, 0.1)
    check("7.5!U35 рентабельность продаж, %", v(REV75, "U35"), 3.3, 0.05)
    check("7.5!F29 выручка 2026 оценка", v(REV75, "F29"), 16387, 0.5)
    check("7.5!AQ19 цена молока б/НДС, тыс. руб./т (для СВОД 21!E21)", v(REV75, "AQ19"), 1.12625, 0.001)

    lines.append("=== 7.4 Себестоимость ===")
    check("7.4!I27 себестоимость итого (контроль 15 178)", v(COST74, "I27"), 15177.91, 0.1)
    check("7.4!I31 отклонение от калькулятора", v(COST74, "I31"), 0.0, 0.15)
    check("7.4!I27 против контроля ТЗ", v(COST74, "I27"), 15178, 0.1)
    check("7.4!F27 себестоимость 2026 оценка", v(COST74, "F27"), 14532, 0.5)

    lines.append("=== 7.6 Финплан ===")
    for addr, exp in (("C37", 17332.2), ("D37", 15177.91), ("F37", 578.0), ("G37", 3.33)):
        check(f"7.6!{addr}", v(FIN76, addr), exp, 0.1)
    for qi, addr in enumerate(("F15", "F25", "F33")):
        show(f"7.6!{addr} прибыль за год по группе {qi + 1}", v(FIN76, addr))
    for addr in ("F38", "F39", "F40", "F41"):
        show(f"7.6!{addr} прибыль за квартал", v(FIN76, addr))

    lines.append("=== 7.7 Помесячно ===")
    for addr, exp in (("C33", 17332.2), ("C35", 15177.91), ("C40", 1576.2), ("C46", 578.0)):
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
    for key, exp, tol in (("rev_total", 17332.2, 0.1), ("cost_total", 15177.91, 0.1), ("vat_total", 1576.2, 0.1),
                          ("profit_total", 578.0, 0.1), ("w_dev", -0.0775, 0.01)):
        check(f"допущение {key}", v(ASM, f"C{asm[key]}"), exp, tol)
    for i, col in enumerate("EHKN"):  # March, June, September, December
        check(f"ЗП нарастающим итогом, квартал {i + 1}", v(ASM, f"{col}{asm['wage_chk']}"), (3050, 3120, 3185, 3264)[i], 0.5)
        check(f"численность нарастающим итогом, квартал {i + 1}", v(ASM, f"{col}{asm['hc_chk']}"), (176.3, 179.3, 180.9, 181.7)[i], 0.05)
    for key in ("br_profit", "br_net", "br_other", "smeta", "inv_inc", "inv_exp", "lease_sub", "lease_pay", "interest", "subsidy"):
        show(f"мост {key}: I II III IV год", [v(ASM, f"{c}{asm[key]}") for c in "CDEFG"])
    for key in ("fund_all_m", "contrib_m", "cost_m", "output_m", "vp_cur_m", "mat_all_m", "va_m", "invest_m"):
        show(f"год всего {key}", v(ASM, f"O{asm[key]}"))
    show("VA на 1 работающего за год", v(ASM, f"O{asm['va_m']}") / 181.7)
    show("контроль инвестиций", v(ASM, f"O{asm['invest_m'] + 1}"))

    # monthly 2026 estimate: cumulative figures of the presentation
    month = facts["month"]
    for i, col in enumerate("EHKN"):
        n = 3 * i + 3
        check(f"2026 оценка: выручка нарастающим итогом, мес. {n}", v(FACT, f"{col}{month['chk_rev']}"), (3292, 6945, 13252, 16387)[i], 0.5)
        check(f"2026 оценка: численность нарастающим итогом, мес. {n}", v(FACT, f"{col}{month['chk_hc']}"), (147.9, 151.3, 153.4, 154.0)[i], 0.05)
        check(f"2026 оценка: заработная плата нарастающим итогом, мес. {n}", v(FACT, f"{col}{month['chk_wage']}"), (2775.1, 2806.6, 2980.7, 2972.6)[i], 0.5)
        check(f"2026 оценка: прибыль от реализации нарастающим итогом, мес. {n}", v(FACT, f"{col}{month['chk_profit']}"), (6, 55, 368, 365)[i], 0.05)
        check(f"2026 оценка: себестоимость нарастающим итогом, мес. {n}", v(FACT, f"{col}{month['chk_cost']}"), (2957, 6195, 11557, 14532)[i], 0.5)
    show("2026 оценка: выручка на 1 работающего (презентация: 22,3 / 45,9 / 86,4 / 105,0)",
         [v(FACT, f"{c}{month['chk_rev_emp']}") for c in "EHKN"])

    lines.append("=== ПРИБЫЛЬ 54 ===")
    for addr, exp, tol in (("E6", 17332.2, 0.1), ("E7", 1576.2, 0.1), ("E9", 15177.91, 0.1), ("E11", 578.0, 0.1),
                           ("E25", 342, 0.001), ("F25", 32, 0.001), ("G25", 80, 0.001), ("H25", 318, 0.001),
                           ("D6", 16387, 0.5), ("D7", 1490, 0.5), ("D9", 14532, 0.5), ("D11", 365, 0.05), ("D25", 94, 0.001),
                           ("E31", 3.3, 0.05), ("E30", 3.8, 0.05), ("D31", 2.2, 0.05)):
        check(f"54!{addr}", v("ПРИБЫЛЬ 54", addr), exp, tol)
    for addr in ("E12", "E13", "E14", "E15", "E16", "E17", "E18", "E19", "E20", "D12", "D13", "D14", "D15", "E28"):
        show(f"54!{addr}", v("ПРИБЫЛЬ 54", addr))

    lines.append("=== ТРУД 37 / ПЛАН ПО ЗП ===")
    for addr, exp, tol in (("E7", 181.7, 0.05), ("E24", 7200.8, 0.5), ("E26", 84, 0.5), ("E27", 3264.0, 0.5),
                           ("F7", 176.3, 0.05), ("G7", 179.3, 0.05), ("H7", 180.9, 0.05),
                           ("F27", 3050, 0.5), ("G27", 3120, 0.5), ("H27", 3185, 0.5),
                           ("D7", 154.0, 0.05), ("D27", 2972.6, 0.5)):
        check(f"37!{addr}", v("ТРУД 37", addr), exp, tol)
    zp = reg["zp"]
    check("ПЛАН ПО ЗП: ЗП 2027 год", v("ПЛАН ПО ЗП", f"Y{zp['y2027']['wage']}"), 3264.0, 0.5)
    check("ПЛАН ПО ЗП: численность 2027 год", v("ПЛАН ПО ЗП", f"Y{zp['y2027']['hc']}"), 181.7, 0.05)
    check("ПЛАН ПО ЗП: ЗП 2026 год", v("ПЛАН ПО ЗП", f"Y{zp['y2026']['wage']}"), 2972.6, 0.5)
    check("ПЛАН ПО ЗП: численность 2026 год", v("ПЛАН ПО ЗП", f"Y{zp['y2026']['hc']}"), 154.0, 0.05)
    check("ПЛАН ПО ЗП: выручка 2027 год", v("ПЛАН ПО ЗП", f"Y{zp['y2027']['rev']}"), 17332.2, 0.1)
    show("ПЛАН ПО ЗП: удельный вес ФЗП в выручке 2027, % (год)", v("ПЛАН ПО ЗП", f"Y{zp['y2027']['rev'] + 1}"))

    S68, T13, VP = "ОСНОВНЫЕ ПОКАЗАТЕЛИ 6.8", "ТАБЛИЦА 13", "ВП2026"
    lines.append("=== ВП2026 ===")
    for addr in ("I13", "K13", "I39", "K39", "I40", "K40", "L40"):
        show(f"ВП2026!{addr}", v(VP, addr))
    check("ВП2026!K40 против формы сх (21 242): отклонение", v(VP, "K40") - 21242, 0.0, 250.0)

    lines.append("=== ТАБЛИЦА 13 ===")
    for addr, exp, tol in (("E55", 17332.1, 0.1), ("D55", 16387, 0.5), ("E60", 15177.91, 0.1), ("D60", 14532, 0.5),
                           ("E65", 578.0, 0.1), ("D65", 365, 0.05), ("E76", 342, 0.001), ("D76", 94, 0.001),
                           ("E78", 3.3, 0.05), ("D78", 2.2, 0.05), ("E77", 3.8, 0.05),
                           ("E90", 181.7, 0.05), ("D90", 154.0, 0.05), ("E91", 3264.0, 0.5), ("D91", 2972.6, 0.5),
                           ("E57", 95.4, 0.05), ("D57", 105.0, 0.05), ("E64", 21.1, 0.05), ("D64", 23.6, 0.05),
                           ("E106", 12412, 0.01), ("AC55", 17332.1, 0.1), ("E46", v(VP, "K40"), 0.001),
                           ("E81", 7200.8, 0.5), ("E95", 7116.8, 0.5), ("E97", 84, 0.5), ("E99", 800, 0.5),
                           ("E103", 700, 0.5), ("D68", 704.4, 0.05), ("D75", -610.4, 0.05)):
        check(f"Т13!{addr}", v(T13, addr), exp, tol)
    for addr in ("K55", "Q55", "W55", "AC55", "K60", "Q60", "W60", "AC60", "K65", "Q65", "W65", "AC65", "K76", "Q76", "W76",
                 "E45", "E54", "E63", "E79", "E82", "E84", "D54", "D63", "D79", "D81", "F51"):
        show(f"Т13!{addr}", v(T13, addr))
    for col, exp in zip(("K", "Q", "W", "AC"), (32, 80, 318, 342)):  # net profit cumulative by quarter
        check(f"Т13!{col}76 чистая прибыль нарастающим итогом", v(T13, f"{col}76"), exp, 0.001)

    lines.append("=== ОСНОВНЫЕ ПОКАЗАТЕЛИ 6.8 ===")
    for addr, exp, tol in (("E43", 17332.1, 0.1), ("D43", 16387, 0.5), ("E46", 15177.91, 0.1), ("D46", 14532, 0.5),
                           ("E47", 578.0, 0.1), ("D47", 365, 0.05), ("E50", 342, 0.001), ("D50", 94, 0.001),
                           ("E51", 181.7, 0.05), ("D51", 154.0, 0.05), ("E52", 3264.0, 0.5), ("D52", 2972.6, 0.5),
                           ("E53", 95.4, 0.05), ("D53", 105.0, 0.05), ("E60", 21.1, 0.05), ("D60", 23.6, 0.05),
                           ("E61", 12412, 0.01), ("E40", v(VP, "K40"), 0.001), ("E49", 3.8, 0.05), ("D49", 2.5, 0.05),
                           ("E8", 9021, 1.0), ("D8", 8758, 0.5), ("E12", 776.9, 0.05), ("D12", 684.0, 0.05)):
        check(f"6.8!{addr}", v(S68, addr), exp, tol)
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
    check("25!W9 себестоимость молока = 7.4!I18 (калькулятор)", v(C25, "W9"), v(COST74, "I18"), 0.001)
    check("25!X9 себестоимость 1 т молока = W9 / U9 x 1000", v(C25, "X9"), v(C25, "W9") / v(C25, "U9") * 1000, 0.5)
    check("25!C17 всего затрат = сумма элементов E..M", v(C25, "C17"), sum(v(C25, f"{c}17") or 0 for c in "EFGHIJKLM"), 0.05)
    check("25!C17 = продукция за вычетом побочной (W17) + побочная (P17)", v(C25, "C17"), v(C25, "W17") + v(C25, "P17"), 0.05)
    check("25!W11 приплод = 10 % к 90 % молока", v(C25, "W11"), v(C25, "W9") / 9, 0.05)
    check("25!D10 материальные затраты = МТЗ 24!J21", v(C25, "D10"), v(MTZ24, "J21"), 0.001)
    check("25!G10 корма = МТЗ 24!J8", v(C25, "G10"), v(MTZ24, "J8"), 0.001)
    check("25!G28+G29 корма до приведения = E15 + E31 листа кормов", v(C25, "G28") + v(C25, "G29"), v(FEED, "E15") + v(FEED, "E31"), 0.001)
    check("корма!E46 итого = коровы + молодняк (с солью и мелом)", v(FEED, "E46"), v(FEED, "E15") + v(FEED, "E31"), 0.001)
    check("корма!F28 молоко на выпойку = 25!X9", v(FEED, "F28"), v(C25, "X9"), 0.001)
    check("26!E25 себестоимость 1 т живого веса = 7.4!H19 (калькулятор), руб.", v(W26, "E25"), v(COST74, "H19"), 1.0)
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
