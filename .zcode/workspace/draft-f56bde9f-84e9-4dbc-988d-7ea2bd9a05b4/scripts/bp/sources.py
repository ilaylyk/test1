"""Hidden source sheets: calculator copies, 2026 facts, 2027 assumptions and cost budget."""
from copy import copy

from openpyxl.styles import Alignment, Font, PatternFill

from .common import (ASM, CALC_COST, CALC_CUM_COL, CALC_MONTH_COL, CALC_PROFIT, CALC_REV, CALC_TOTAL_COL, FACT,
                     MONTHS_RU, col_shift, new_sheet, q, ref, style_cell, style_header)

SRC_CALC = "inputs/calc4/calc_v2.xlsx"
SRC_VP = "inputs/dop/vp2026.xlsx"  # the expected gross output of 2026 by product (the sheet «ДЕКАБРЬ ожидаемое»)
PLAN77 = "ПЛАН РЕАЛИЗ 7.7"
FORM = "форма сх 2026–2030, лист «ТЭП (2)»"  # the branch form of 08.12.2026: the estimate of 2026 and the plan of 2027


# ----------------------------------------------------------------------------------------------
# Calculator copies
# ----------------------------------------------------------------------------------------------
def copy_sheet(src, wb, title: str):
    ws = new_sheet(wb, title, tab_color="FF00B0F0", hidden=True)
    for row in src.iter_rows():
        for c in row:
            if c.value is None and not c.has_style:
                continue
            n = ws.cell(row=c.row, column=c.column, value=c.value)
            if c.has_style:
                n.font = copy(c.font)
                n.fill = copy(c.fill)
                n.border = copy(c.border)
                n.alignment = copy(c.alignment)
                n.number_format = c.number_format
    for key, dim in src.column_dimensions.items():
        if dim.width:
            ws.column_dimensions[key].width = dim.width
    for key, dim in src.row_dimensions.items():
        if dim.height:
            ws.row_dimensions[key].height = dim.height
    for mr in src.merged_cells.ranges:
        ws.merge_cells(str(mr))
    return ws


def _guard(ws, num_row: int, den_row: int, fmt: str = "0.00") -> None:
    """Cumulative ratio columns: replace x/y with IF(y=0,0,x/y) to avoid #DIV/0!."""
    for cum in CALC_CUM_COL:
        ws[f"{cum}{num_row}"].value = f"=IF({cum}{den_row}=0,0,{cum}{num_row}/{cum}{den_row})"
        ws[f"{cum}{num_row}"].number_format = fmt


def build_calculator(wb, calc_path: str) -> None:
    from openpyxl import load_workbook
    src = load_workbook(calc_path)
    for name in (CALC_REV, CALC_COST, CALC_PROFIT):
        copy_sheet(src[name], wb, name)
    ws = wb[CALC_REV]
    # price rows (w/o VAT, with VAT) = cumulative revenue / cumulative tonnes
    for ton, r_net, r_vat in ((6, 7, 8), (11, 12, 13), (16, 17, 18), (21, 22, 23)):
        for cum in CALC_CUM_COL:
            ws[f"{cum}{r_net}"].value = f"=IF({cum}{ton}=0,0,{cum}{r_net + 2}/{cum}{ton})"
            ws[f"{cum}{r_vat}"].value = f"=IF({cum}{ton}=0,0,{cum}{r_vat + 2}/{cum}{ton})"
        for col in CALC_MONTH_COL:
            ws[f"{col}{r_net}"].number_format = "0.00"
            ws[f"{col}{r_vat}"].number_format = "0.00"
    ws = wb[CALC_COST]
    for ton, r_price in ((6, 7), (9, 10), (12, 13), (15, 16)):
        for cum in CALC_CUM_COL:
            ws[f"{cum}{r_price}"].value = f"=IF({cum}{ton}=0,0,{cum}{r_price + 1}/{cum}{ton})"
        for col in CALC_MONTH_COL:
            ws[f"{col}{r_price}"].number_format = "0.00"
    ws = wb[CALC_PROFIT]
    for den, r_rent in ((7, 9), (12, 14), (17, 19), (22, 24), (27, 29), (32, 34), (37, 39), (42, 44),
                        (49, 51), (57, 59)):
        for cum in CALC_CUM_COL:
            ws[f"{cum}{r_rent}"].value = f"=IF({cum}{den}=0,0,{cum}{r_rent - 1}/{cum}{den})"
            ws[f"{cum}{r_rent}"].number_format = "0.0%"
        for col in CALC_MONTH_COL:
            ws[f"{col}{r_rent}"].value = f"=IF({col}{den}=0,0,{col}{r_rent - 1}/{col}{den})"
            ws[f"{col}{r_rent}"].number_format = "0.0%"
    for col in CALC_MONTH_COL + [CALC_TOTAL_COL]:
        ws[f"{col}53"].number_format = "0.00%"
    # a short note in each copy: the plan by product (the copies of the calculator of the branch keep its layout and figures)
    for name, title, note in ((CALC_REV, "ПЛАН РЕАЛИЗАЦИИ ПРОДУКЦИИ", "План реализации продукции на 2027 год по видам (помесячно)"),
                              (CALC_COST, "ПЛАН СЕБЕСТОИМОСТИ ПРОДУКЦИИ",
                               "План себестоимости реализованной продукции на 2027 год по видам (помесячно)"),
                              (CALC_PROFIT, "РАСЧЁТ ПРИБЫЛИ ОТ РЕАЛИЗАЦИИ И РЕНТАБЕЛЬНОСТИ",
                               "Расчёт прибыли от реализации и рентабельности на 2027 год по видам (помесячно)")):
        w = wb[name]
        w["A2"] = title  # the title of the copy: a plan of the business plan, not a reference to a side file
        w["AB1"] = note
        w["AB1"].font = Font(name="Times New Roman", size=9, italic=True)


# ----------------------------------------------------------------------------------------------
# 2026 facts
# ----------------------------------------------------------------------------------------------
# (label, key, value, unit, note) — sources: the branch form (форма сх 2026–2030, the sheet «ТЭП (2)» of 08.12.2026), the
# expected gross output of the branch, the BP file
FACT_ROWS = [
    ("Выручка от реализации продукции, работ, услуг", "rev", 16387, "тыс. руб.", FORM + ", оценка 2026 (с НДС)"),
    ("Себестоимость реализованной продукции", "cost", 14532, "тыс. руб.", FORM + ", оценка 2026"),
    ("Прибыль от реализации", "profit", 365, "тыс. руб.", FORM + ", оценка 2026"),
    ("Рентабельность продаж", "rent_sales", 2.2, "%", FORM + ", оценка 2026"),
    ("Чистая прибыль", "net", 94, "тыс. руб.", FORM + ", оценка 2026"),
    ("Среднемесячная заработная плата", "wage", 2972.6, "руб.", FORM + ", оценка 2026"),
    ("Среднесписочная численность", "hc", 154.0, "чел.", FORM + ", оценка 2026"),
    ("Выручка на 1 работающего", "rev_emp", 105.0, "тыс. руб./чел.", FORM + ", оценка 2026"),
    ("Добавленная стоимость на 1 работающего", "va_emp", 23.6, "тыс. руб./чел.", FORM + ", оценка 2026"),
    ("Валовая продукция в сопоставимых ценах", "vp", 22421.43, "тыс. руб.", FORM + ", оценка 2026"),
    ("  в т.ч. растениеводство", "vp_crop", 8635.95, "тыс. руб.", FORM + ", оценка 2026"),
    ("  в т.ч. животноводство", "vp_liv", 13785.48, "тыс. руб.", FORM + ", оценка 2026"),
    ("Валовой надой молока", "milk_prod", 8758, "т", FORM + ", оценка 2026"),
    ("Удой на 1 фуражную корову", "yield", 7426, "кг", FORM + ", оценка 2026"),
    ("Продукция выращивания КРС", "grow", 705.4, "т", "Ожидаемая валовая продукция 2026 года (файл филиала от 01.12.2026)"),
    ("Валовый привес КРС", "gain", 684.0, "т", FORM + ", оценка 2026"),
    ("Среднесуточный привес", "adg", 725, "г", FORM + ", оценка 2026"),
    ("Продажа молока (физ. вес)", "milk_sold", 8148, "т", FORM + ", оценка 2026"),
    ("Продажа мяса КРС (зачётный вес)", "meat_sold", 638.7, "т", FORM + ", оценка 2026"),
    ("  в т.ч. прибыль от реализации продукции растениеводства", "profit_crop", 187.0, "тыс. руб.", FORM + ", оценка 2026"),
    ("  в т.ч. прибыль от реализации продукции животноводства", "profit_liv", 159.0, "тыс. руб.", FORM + ", оценка 2026"),
    ("Расходы по организации и управлению (счёт 26)", "acc26", 489, "тыс. руб.", "ПРОГРАММА РЕАЛИЗАЦИИ 23, оценка филиала"),
    # cost structure and gross output 2026 (ТАБЛИЦА 13 of the source BP file)
    ("Материальные затраты + прочие затраты", "mat", 26891, "тыс. руб.", "ТАБЛИЦА 13, оценка 2026 (26 605 + 286)"),
    ("  в том числе прочие затраты", "other", 286, "тыс. руб.", "ТАБЛИЦА 13, оценка 2026"),
    ("Амортизация", "depr", 3791, "тыс. руб.", "План 2026: 3 791"),
    ("Валовая продукция в действующих ценах", "vp_cur", 27448, "тыс. руб.", "ТАБЛИЦА 13, оценка 2026 (проект файла)"),
]
# the production indicators of the form (лист «ТЭП (2)»): (key, label, 2026 estimate, 2027 plan, unit, format). They are the
# targets of the production programme: bp/programme.py brings the yellow sheets to them, the summary forms read the sheets.
FORM_ROWS = [
    ("milk_total", "Валовый надой молока", 8758, 9371, "тонн", "#,##0"),
    # in МОЛОКО 19 the yield is the gross milk yield less the milk fed to the calves, per a cow:
    # (9 371 − 103,3) т / 1 180 коров = 7 854 kg — the figure of the form
    ("milk_yield", "Удой на 1 фуражную корову", 7426, 7854, "кг", "#,##0"),
    ("adg", "Среднесуточный привес КРС", 725, 790, "грамм", "#,##0"),
    ("milk_sold", "Реализация молока (физический вес)", 8148, 8808, "тонн", "#,##0"),
    ("corn_silage", "Площадь под кукурузу на силос и зелёный корм", 725, 675, "га", "#,##0"),
    ("feed_total", "Заготовлено травяных кормов", 9177, 14256, "тонн к. ед.", "#,##0"),
    ("feed_head", "Кормов на 1 условную голову", 62.8, 63.8, "ц к. ед.", "0.0"),
]
AGRO_2026 = 4434  # the agricultural land of the estimate of 2026 (the form), га — the same as in the plan of 2027
HC_ACTUAL_11M_2026 = 154.7  # the actual average headcount of January–November 2026 (the leading economist of the branch, 13.12.2026)
REV_2027 = 17775.03  # the revenue of 2027 with VAT, thousand rubles: the total of the plan of sales (the form: 17 775)


def form_value(key: str, year: int):
    """A figure of the form by the key of FORM_ROWS: year 2026 (the estimate) or 2027 (the plan)."""
    return next(v26 if year == 2026 else v27 for k, _, v26, v27, *_ in FORM_ROWS if k == key)


def fact_value(key: str):
    return next(v for _, k, v, *_ in FACT_ROWS if k == key)

# quarterly (cumulative) 2026 estimate: Q1, H1, 9M, year
FACT_Q = {
    "rev": (3292, 6945, 13252, 16387), "cost": (2957, 6195, 11557, 14532), "profit": (6, 55, 368, 365),
    "net": (3, 61, 108, 94), "wage": (2775.1, 2806.6, 2980.7, 2972.6), "hc": (147.9, 151.3, 153.4, 154.0),
    "rev_emp": (22.3, 45.9, 86.4, 105.0), "va_emp": (13.5, 28.5, 31.2, 23.6),
}


# monthly structure of the 2026 plan (draft left in the BP file): used to spread the 2026 estimate over months
PLAN_REV_2026 = [1157.651, 1058.761, 1193.671, 1157.803, 1195.407, 1244.302, 2086.916, 2624.049, 1353.653, 1356.292, 1179.834, 1179.627]
PLAN_COST_2026 = [1194.186, 982.171, 1128.932, 1114.012, 1092.837, 1132.848, 1745.81, 2242.209, 1293.739, 1109.697, 1119.61, 1119.588]
PLAN_HC_2026 = [152, 152, 152, 152, 152, 159, 170, 170, 170, 170, 170, 170]
PLAN_FUND_2026 = [410, 408, 462, 470, 445, 505, 449.8, 587, 524, 460, 545, 545]
PLAN_CONTRACT_2026 = [5, 5, 5, 5, 5, 5, 10, 10, 10, 6, 5, 5]
# 2026 bridge by quarter, cumulative (corrected plan 2026: "БП 2026 с корректировкой 12 месяцев")
BRIDGE_2026 = {
    "smeta": (120.4, 240.9, 361.3, 481.7), "inv_inc": (4.0, 8.0, 12.0, 16.0), "inv_exp": (45.8, 91.5, 137.3, 183.0),
    "lease_sub": (150.0, 308.0, 408.0, 551.0), "lease_pay": (186.0, 372.0, 658.0, 991.0), "interest": (0.9, 1.7, 2.6, 3.4),
}


class Facts:
    """Registry of cell references on К_ФАКТ 2026."""

    def __init__(self):
        self.row: dict[str, int] = {}
        self.qrow: dict[str, int] = {}
        self.by_product: dict[str, dict[str, int]] = {}
        self.bridge: dict[str, int] = {}
        self.month: dict[str, int] = {}

    def m(self, key: str, i: int) -> str:
        """Monthly estimate 2026, month i (0..11)."""
        return ref(FACT, f"{col_shift('C', i)}{self.month[key]}")

    def mcum(self, key: str, i: int) -> str:
        """Monthly estimate 2026, cumulative January..month i."""
        return f"SUM({q(FACT)}!$C${self.month[key]}:{col_shift('C', i)}{self.month[key]})"

    def mcum_avg(self, key: str, i: int) -> str:
        """Monthly estimate 2026, running average January..month i."""
        return f"AVERAGE({q(FACT)}!$C${self.month[key]}:{col_shift('C', i)}{self.month[key]})"

    def br(self, key: str, i: int) -> str:
        """2026 bridge, cumulative by quarter (i = 0..3)."""
        return ref(FACT, f"{'CDEF'[i]}{self.bridge[key]}")


def build_facts(wb) -> Facts:
    fx = Facts()
    ws = new_sheet(wb, FACT, tab_color="FF7030A0")
    ws["A1"] = 'Факт 2026 года (оценка) — исходные данные для граф «Факт 2026 (оценка)» форм бизнес-плана 2027'
    ws["A1"].font = Font(name="Times New Roman", size=12, bold=True)
    for col, txt in zip("ABCD", ("Показатель", "Значение", "Ед. изм.", "Источник")):
        ws[f"{col}3"] = txt
        style_header(ws, f"{col}3")
    ws.column_dimensions["B"].width = 50
    ws.column_dimensions["C"].width = 14
    ws.column_dimensions["D"].width = 14
    ws.column_dimensions["E"].width = 80
    r = 4
    for label, key, val, unit, note in FACT_ROWS:
        ws[f"A{r}"], ws[f"B{r}"], ws[f"C{r}"], ws[f"D{r}"], ws[f"E{r}"] = r - 3, label, val, unit, note
        style_cell(ws, f"A{r}")
        style_cell(ws, f"B{r}", "0.0" if isinstance(val, float) else "#,##0", bold=True, fill="FFFFF2CC")
        style_cell(ws, f"C{r}")
        style_cell(ws, f"D{r}")
        style_cell(ws, f"E{r}", align="left")
        fx.row[key] = r
        r += 1
    # derived: taxes out of revenue = revenue − cost − sales profit (presentation)
    ws[f"A{r}"], ws[f"B{r}"] = r - 3, "Налоги и сборы, исчисляемые из выручки"
    ws[f"C{r}"] = f"=C{fx.row['rev']}-C{fx.row['cost']}-C{fx.row['profit']}"
    ws[f"D{r}"], ws[f"E{r}"] = "тыс. руб.", "Расчёт: выручка − себестоимость − прибыль от реализации"
    style_cell(ws, f"A{r}")
    style_cell(ws, f"B{r}", align="left")
    style_cell(ws, f"C{r}", "#,##0.0")
    style_cell(ws, f"D{r}")
    style_cell(ws, f"E{r}", align="left")
    fx.row["taxes"] = r
    r += 1
    # derived: value added per the control figure (23.6 x headcount) and the production volume it implies
    def derived(key, label, formula, unit, note):
        nonlocal r
        ws[f"A{r}"], ws[f"B{r}"], ws[f"C{r}"], ws[f"D{r}"], ws[f"E{r}"] = r - 3, label, formula, unit, note
        style_cell(ws, f"A{r}")
        style_cell(ws, f"B{r}", align="left")
        style_cell(ws, f"C{r}", "#,##0.0")
        style_cell(ws, f"D{r}")
        style_cell(ws, f"E{r}", align="left")
        fx.row[key] = r
        r += 1

    derived("va", "Добавленная стоимость (добавленная стоимость на 1 работающего x численность)",
            f"=C{fx.row['va_emp']}*C{fx.row['hc']}", "тыс. руб.", "23,6 тыс. руб./чел. x 154,0 чел. (форма сх, оценка 2026)")
    derived("output", "Объём производства продукции (работ, услуг) в текущих ценах за вычетом налогов",
            f"=C{fx.row['mat']}+C{fx.row['va']}", "тыс. руб.", "Материальные затраты с прочими + добавленная стоимость")
    derived("pay_list", "Расходы на оплату труда списочного состава за год",
            f"=C{fx.row['wage']}*C{fx.row['hc']}*12/1000", "тыс. руб.", "Среднемесячная заработная плата x численность x 12")
    r += 1
    ws[f"B{r}"] = "Оценка 2026 года нарастающим итогом по периодам"
    ws[f"B{r}"].font = Font(name="Times New Roman", size=11, bold=True)
    r += 1
    for col, txt in zip("ABCDE", ("Показатель", "январь-март", "январь-июнь", "январь-сентябрь", "январь-декабрь")):
        ws[f"{col}{r}"] = txt
        style_header(ws, f"{col}{r}")
    r += 1
    for key in ("rev", "cost", "profit", "net", "wage", "hc", "rev_emp", "va_emp"):
        label = next(x[0] for x in FACT_ROWS if x[1] == key)
        ws[f"A{r}"] = label
        style_cell(ws, f"A{r}", align="left")
        for col, val in zip("BCDE", FACT_Q[key]):
            ws[f"{col}{r}"] = val
            style_cell(ws, f"{col}{r}", "0.0" if isinstance(val, float) else "#,##0", fill="FFFFF2CC")
        fx.qrow[key] = r
        r += 1

    # ---- 2026 estimate by product: the revenue of milk and cattle — the estimate of the branch (the BP file); the profit by
    # industry — the form; crop growing and the cost factor are the balances up to the totals of revenue and cost
    r += 1
    ws[f"A{r}"] = ("Оценка 2026 года в разрезе продукции: выручка по молоку и КРС — по оценке филиала из файла БП; прибыль по "
                   "отраслям — по форме сх; растениеводство и себестоимость животноводства — баланс до итогов выручки и себестоимости")
    ws[f"A{r}"].font = Font(name="Times New Roman", size=11, bold=True)
    r += 1
    heads = ("Продукция", "Кол-во, т", "Цена без НДС, руб/т", "Выручка с НДС", "НДС", "Выручка без НДС",
             "Себестоимость", "Прибыль", "Примечание")
    for col, txt in zip("ABCDEFGHI", heads):
        ws[f"{col}{r}"] = txt
        style_header(ws, f"{col}{r}")
    r += 1
    first = r
    k = r  # the factor brings the costs of milk and cattle of the branch estimate to the profit of livestock of the form
    milk_row, meat_row, works_row, crops_row, total_row = r + 1, r + 2, r + 3, r + 4, r + 5
    r += 1
    # milk: 8147.92 t phys (СВОД РЕАЛИЗАЦИЯ 21!D10), fat 3.81 %, зачётный вес, price 1105.05 rub/t (7.5!E19 of the source)
    ws[f"A{r}"] = "Молоко (зачётный вес)"
    ws[f"B{r}"] = "=ROUND('СВОД РЕАЛИЗАЦИЯ 21'!D10*3.81/3.6,2)"
    ws[f"C{r}"] = 1105.05
    ws[f"D{r}"] = f"=ROUND(B{r}*C{r}*1.1/1000,0)"
    ws[f"E{r}"] = f"=ROUND(D{r}*10/110,1)"
    ws[f"F{r}"] = f"=D{r}-E{r}"
    ws[f"G{r}"] = f"=ROUND(B{r}*0.9306*$C${k},1)"
    ws[f"H{r}"] = f"=F{r}-G{r}"
    ws[f"I{r}"] = "физ. вес 8147,92 т × 0,9306 тыс. руб/т × коэффициент (вкладка 7.4, оценка филиала)"
    fx.by_product["milk"] = {"row": r}
    r += 1
    ws[f"A{r}"] = "КРС (мясо)"
    ws[f"B{r}"] = "='СВОД РЕАЛИЗАЦИЯ 21'!D6"
    ws[f"C{r}"] = 3781.83
    ws[f"D{r}"] = f"=ROUND(B{r}*C{r}*1.1/1000,0)"
    ws[f"E{r}"] = f"=ROUND(D{r}*10/110,1)"
    ws[f"F{r}"] = f"=D{r}-E{r}"
    ws[f"G{r}"] = f"=ROUND(B{r}*7.8*$C${k},1)"
    ws[f"H{r}"] = f"=F{r}-G{r}"
    ws[f"I{r}"] = "638,7 т × 7,8 тыс. руб/т × коэффициент (вкладка 7.4, оценка филиала)"
    fx.by_product["meat"] = {"row": r}
    r += 1
    ws[f"A{r}"] = "Работы и услуги (прочая выручка)"
    ws[f"B{r}"] = "х"
    # the profit of the other sales is the remainder of the form after crop and livestock growing; the revenue = cost + profit + VAT 20 %
    other_profit = f"($C${fx.row['profit']}-$C${fx.row['profit_crop']}-$C${fx.row['profit_liv']})"
    ws[f"D{r}"] = f"=ROUND((G{r}+{other_profit})*1.2,1)"
    ws[f"E{r}"] = f"=ROUND(D{r}*20/120,1)"
    ws[f"F{r}"] = f"=D{r}-E{r}"
    ws[f"G{r}"] = f"=ROUND(1.2*$C${fx.row['cost']}/13898.6,1)"
    ws[f"H{r}"] = f"=F{r}-G{r}"
    ws[f"I{r}"] = "себестоимость — факт 2025 г. (1,2 тыс. руб.) × рост себестоимости 2026/2025; прибыль — остаток формы сх; НДС 20 %"
    fx.by_product["works"] = {"row": r}
    r += 1
    ws[f"A{r}"] = "Растениеводство (все культуры)"
    ws[f"B{r}"] = "х"
    ws[f"D{r}"] = f"=$C${fx.row['rev']}-D{milk_row}-D{meat_row}-D{works_row}"
    # VAT is the balancing item too, so that the block ties exactly to revenue / cost / profit of the form
    ws[f"E{r}"] = f"=$C${fx.row['rev']}-$C${fx.row['cost']}-$C${fx.row['profit']}-E{milk_row}-E{meat_row}-E{works_row}"
    ws[f"F{r}"] = f"=D{r}-E{r}"
    ws[f"G{r}"] = f"=$C${fx.row['cost']}-G{milk_row}-G{meat_row}-G{works_row}"
    ws[f"H{r}"] = f"=F{r}-G{r}"
    ws[f"I{r}"] = "баланс до итогов формы сх: выручка, НДС и себестоимость (разрез по культурам заполнить по данным учёта)"
    fx.by_product["crops"] = {"row": r}
    r += 1
    ws[f"A{r}"] = "Итого"
    for col in "DEFGH":
        ws[f"{col}{r}"] = f"={col}{milk_row}+{col}{meat_row}+{col}{works_row}+{col}{crops_row}"
    fx.by_product["total"] = {"row": r}
    last = r
    # the factor: the costs of milk and cattle keep the proportion of the branch estimate, their sum gives the profit of the form
    ws[f"B{k}"] = "Коэффициент к оценке филиала (себестоимость молока и КРС в сумме даёт прибыль животноводства формы сх)"
    ws[f"C{k}"] = f"=(F{milk_row}+F{meat_row}-$C${fx.row['profit_liv']})/(B{milk_row}*0.9306+B{meat_row}*7.8)"
    ws[f"I{k}"] = "оценка филиала сохраняется в пропорции между молоком и КРС"
    fx.row["cost_factor"] = k
    for rr in range(first, last + 1):
        for col in "ABCDEFGHI":
            style_cell(ws, f"{col}{rr}", "0.0" if col != "B" else "#,##0.00",
                       bold=(rr == last), fill=("FFEDEDED" if rr == last else None),
                       align=("left" if col in "AI" else "center"))
    style_cell(ws, f"C{k}", "0.0000", fill="FFFFF2CC")
    r += 2
    ws[f"A{r}"] = "Контроль: выручка / себестоимость / прибыль итога против формы сх"
    for col, key in zip("DGH", ("rev", "cost", "profit")):
        ws[f"{col}{r}"] = f"={col}{last}-$C${fx.row[key]}"
        style_cell(ws, f"{col}{r}", "0.00", fill="FFE2EFDA")
    style_cell(ws, f"A{r}", align="left")
    fx.by_product["control"] = {"row": r}
    r += 1
    ws[f"A{r}"] = "Контроль: прибыль растениеводства / животноводства / прочей реализации против формы сх"
    for col, f, key in zip("DEF", (f"H{crops_row}", f"H{milk_row}+H{meat_row}", f"H{works_row}"),
                           ("profit_crop", "profit_liv", "other")):
        base = other_profit if key == "other" else f"$C${fx.row[key]}"  # the other sales: the remainder of the form
        ws[f"{col}{r}"] = f"={f}-{base}"
        style_cell(ws, f"{col}{r}", "0.00", fill="FFE2EFDA")
    style_cell(ws, f"A{r}", align="left")
    fx.by_product["control_industry"] = {"row": r}

    # ---- 2026 bridge "sales profit -> net profit" (cumulative); other items at the level of the corrected plan 2026
    r += 2
    ws[f"B{r}"] = ("Оценка 2026: мост «прибыль от реализации → чистая прибыль» нарастающим итогом "
                   "(прочие статьи — на уровне плана 2026, дотации — баланс до чистой прибыли оценки 2026)")
    ws[f"B{r}"].font = Font(name="Times New Roman", size=11, bold=True)
    r += 1
    for col, txt in zip("BCDEFG", ("Показатель", "январь-март", "январь-июнь", "январь-сентябрь", "январь-декабрь", "Источник")):
        ws[f"{col}{r}"] = txt
        style_header(ws, f"{col}{r}")
    r += 1
    first = r
    ws[f"B{r}"] = "Прибыль от реализации"
    ws[f"B{r + 1}"] = "Чистая прибыль"
    for i, col in enumerate("CDEF"):
        ws[f"{col}{r}"] = f"={'BCDE'[i]}{fx.qrow['profit']}"
        ws[f"{col}{r + 1}"] = f"={'BCDE'[i]}{fx.qrow['net']}"
    fx.bridge["profit_q"], fx.bridge["net_q"] = r, r + 1
    r += 2
    for key, label, note in (("smeta", "расходы по смете потребления", "План 2026: 481,7 (равномерно)"),
                             ("inv_inc", "доходы от продажи основных средств", "План 2026: 16 (равномерно)"),
                             ("inv_exp", "расходы по выбытию ОС и падеж", "План 2026: 183 (равномерно)"),
                             ("lease_sub", "субсидия на возмещение лизинговых платежей", "План 2026: 150 / 158 / 100 / 143"),
                             ("lease_pay", "лизинговые платежи", "План 2026: 186 / 186 / 286 / 333"),
                             ("interest", "расходы на проценты по кредитам", "План 2026: 3,4 (равномерно)"),
                             ("subsidy", "доходы от государственных дотаций (баланс)", "Добирается до чистой прибыли оценки 2026")):
        ws[f"B{r}"] = label
        if key != "subsidy":  # subsidies are the balancing formula written below
            for i, col in enumerate("CDEF"):
                ws[f"{col}{r}"] = BRIDGE_2026[key][i]
        ws[f"G{r}"] = note
        fx.bridge[key] = r
        r += 1
    pq, nq = fx.bridge["profit_q"], fx.bridge["net_q"]
    sm, ii, ie, ls, lp, it, sub = (fx.bridge[k] for k in ("smeta", "inv_inc", "inv_exp", "lease_sub", "lease_pay", "interest", "subsidy"))
    for col in "CDEF":
        ws[f"{col}{sub}"] = f"={col}{nq}-{col}{pq}+{col}{sm}-{col}{ii}+{col}{ie}-{col}{ls}+{col}{lp}+{col}{it}"
    for rr in range(first, r):
        style_cell(ws, f"B{rr}", align="left")
        for col in "CDEF":
            style_cell(ws, f"{col}{rr}", "0.0", fill=("FFFFF2CC" if rr not in (pq, nq, sub) else None))
        if ws[f"G{rr}"].value:
            ws[f"G{rr}"].font = Font(name="Times New Roman", size=9, italic=True)
    ws.column_dimensions["G"].width = 46

    # ---- 2026 estimate by month: monthly structure of the plan scaled to the cumulative figures of the presentation
    r += 2
    ws[f"B{r}"] = ("Оценка 2026 по месяцам: месячная структура плана 2026, приведённая по кварталам к итоговым цифрам оценки 2026 "
                   "(выручка, себестоимость, прибыль, численность, заработная плата)")
    ws[f"B{r}"].font = Font(name="Times New Roman", size=11, bold=True)
    r += 1
    for i, txt in enumerate(MONTHS_RU):
        ws[f"{col_shift('C', i)}{r}"] = txt
        style_header(ws, f"{col_shift('C', i)}{r}")
    ws[f"O{r}"], ws[f"P{r}"] = "Итого 2026", "Ед. изм."
    style_header(ws, f"O{r}")
    style_header(ws, f"P{r}")
    r += 1

    def put_row(key, label, cells, unit, fmt="0.0", fill=None):
        nonlocal r
        ws[f"B{r}"] = label
        style_cell(ws, f"B{r}", align="left")
        for i, val in enumerate(cells):
            col = col_shift("C", i)
            if val is not None:
                ws[f"{col}{r}"] = val
            style_cell(ws, f"{col}{r}", fmt, fill=fill)
        ws[f"P{r}"] = unit
        fx.month[key] = r
        r += 1
        return r - 1

    def put_row(key, label, cells, unit, fmt="0.0", fill=None, total=None):
        """One monthly row: C..N months, O total (optional formula template with {r}), P unit."""
        nonlocal r
        ws[f"B{r}"] = label
        style_cell(ws, f"B{r}", align="left")
        for i, val in enumerate(cells):
            col = col_shift("C", i)
            if val is not None:
                ws[f"{col}{r}"] = val
            style_cell(ws, f"{col}{r}", fmt, fill=fill)
        if total:
            ws[f"O{r}"] = total.format(r=r)
            style_cell(ws, f"O{r}", fmt, bold=True, fill="FFEDEDED")
        ws[f"P{r}"] = unit
        fx.month[key] = r
        r += 1
        return r - 1

    def scaled_series(key_plan, label_plan, plan, key_f, label_f, key_est, label_est, target, unit, fmt="0.0"):
        """Plan inputs, quarterly factors (quarter-end columns) and the estimate = plan x factor."""
        row_plan, row_f, row_est = r, r + 1, r + 2
        f_cells, est_cells = [None] * 12, []
        for i in range(12):
            q = i // 3
            c, first = col_shift("C", i), col_shift("C", 3 * q)
            prev = "" if q == 0 else f"-SUM($C${row_est}:{col_shift('C', 3 * q - 1)}{row_est})"
            f_cells[i] = f"=({target(q)}{prev})/SUM({first}{row_plan}:{c}{row_plan})"
            est_cells.append(f"={c}{row_plan}*${'EHKN'[q]}${row_f}")
        put_row(key_plan, label_plan, plan, unit, fmt=fmt, fill="FFFFF2CC", total="=SUM(C{r}:N{r})")
        put_row(key_f, label_f, f_cells, "коэфф.", fmt="0.0000")
        put_row(key_est, label_est, est_cells, unit, fmt=fmt, total="=SUM(C{r}:N{r})")
        return row_plan, row_f, row_est

    rp, _, rv = scaled_series("plan_rev", "Выручка с НДС — план 2026 (месячная структура проекта БП)", PLAN_REV_2026,
                              "f_rev", "  фактор приведения к оценке (в колонке последнего месяца квартала)",
                              "rev", "Выручка с НДС — оценка 2026", lambda q: fxq(fx, "rev", q), "тыс. руб.")
    cp, _, ct = scaled_series("plan_cost", "Себестоимость — план 2026 (месячная структура проекта БП)", PLAN_COST_2026,
                              "f_cost", "  фактор приведения к оценке", "cost", "Себестоимость — оценка 2026",
                              lambda q: fxq(fx, "cost", q), "тыс. руб.")
    # profit of the quarter (presentation) is spread over its months proportionally to the plan margin (revenue − cost)
    profit_cells = []
    for i in range(12):
        q = i // 3
        c, m1, m2, m3 = col_shift("C", i), col_shift("C", 3 * q), col_shift("C", 3 * q + 1), col_shift("C", 3 * q + 2)
        prev = "0" if q == 0 else fxq(fx, "profit", q - 1)
        margin_q = f"({m1}{rp}-{m1}{cp}+{m2}{rp}-{m2}{cp}+{m3}{rp}-{m3}{cp})"
        profit_cells.append(f"=({fxq(fx, 'profit', q)}-{prev})*({c}{rp}-{c}{cp})/{margin_q}")
    pf = put_row("profit", "Прибыль от реализации — оценка 2026 (прибыль квартала пропорционально марже плана)", profit_cells, "тыс. руб.",
                 total="=SUM(C{r}:N{r})")
    tax_cells = [f"={col_shift('C', i)}{rv}-{col_shift('C', i)}{ct}-{col_shift('C', i)}{pf}" for i in range(12)]
    put_row("taxes", "Налоги и сборы из выручки — оценка 2026 (баланс)", tax_cells, "тыс. руб.", total="=SUM(C{r}:N{r})")
    hp, _, hc = scaled_series("plan_hc", "Среднесписочная численность — план 2026", PLAN_HC_2026,
                              "f_hc", "  фактор приведения к оценке", "hc", "Среднесписочная численность — оценка 2026",
                              lambda q: f"{fxq(fx, 'hc', q)}*{3 * (q + 1)}", "чел.", fmt="0.0")
    ws[f"O{hc}"] = f"=AVERAGE(C{hc}:N{hc})"
    style_cell(ws, f"O{hc}", "0.0", bold=True, fill="FFEDEDED")
    cn = put_row("contract", "Договорники и внешние совместители — оценка 2026 (на уровне плана)", PLAN_CONTRACT_2026, "тыс. руб.",
                 fill="FFFFF2CC", total="=SUM(C{r}:N{r})")
    fp, _, fd = scaled_series("plan_fund", "Фонд заработной платы всего (с договорниками) — план 2026", PLAN_FUND_2026,
                              "f_fund", "  фактор приведения к оценке", "fund",
                              "Фонд заработной платы всего (с договорниками) — оценка 2026",
                              lambda q: f"{fxq(fx, 'wage', q)}*{fxq(fx, 'hc', q)}*{3 * (q + 1)}/1000+SUM($C${cn}:{col_shift('C', 3 * q + 2)}{cn})",
                              "тыс. руб.", fmt="0.00")
    wage_cells = [f"=({col_shift('C', i)}{fd}-{col_shift('C', i)}{cn})/{col_shift('C', i)}{hc}*1000" for i in range(12)]
    put_row("wage", "Среднемесячная заработная плата — оценка 2026", wage_cells, "руб.")
    chk = {}
    for key, label, months in (("hc", "Контроль: численность нарастающим итогом, чел", "avg"),
                               ("fund", "Контроль: ФОТ списочного состава нарастающим итогом, тыс. руб.", "sum"),
                               ("wage", "Контроль: заработная плата нарастающим итогом, руб.", "wage"),
                               ("rev", "Контроль: выручка нарастающим итогом, тыс. руб.", "sum"),
                               ("cost", "Контроль: себестоимость нарастающим итогом, тыс. руб.", "sum"),
                               ("profit", "Контроль: прибыль от реализации нарастающим итогом, тыс. руб.", "sum"),
                               ("rev_emp", "Контроль: выручка на 1 работающего нарастающим итогом, тыс. руб./чел.", "rev_emp")):
        cells = [None] * 12
        for i in (2, 5, 8, 11):
            c = col_shift("C", i)
            if months == "avg":
                cells[i] = f"=AVERAGE($C${hc}:{c}{hc})"
            elif months == "sum":
                cells[i] = f"=SUM($C${fx.month[key]}:{c}{fx.month[key]})"
            elif months == "wage":
                cells[i] = f"=(SUM($C${fd}:{c}{fd})-SUM($C${cn}:{c}{cn}))/SUM($C${hc}:{c}{hc})*1000"
            else:
                cells[i] = f"=SUM($C${rv}:{c}{rv})/AVERAGE($C${hc}:{c}{hc})"
        chk[key] = put_row("chk_" + key, label, cells, "", fmt="0.0", fill="FFE2EFDA")
    fx.month.update({"chk_" + k: v for k, v in chk.items()})
    ws.freeze_panes = "A4"
    return fx


def fx(fx_obj: Facts, key: str, absolute: bool = True) -> str:
    return ref(FACT, f"$C${fx_obj.row[key]}" if absolute else f"C{fx_obj.row[key]}")


def fxq(fx_obj: Facts, key: str, idx: int) -> str:
    """Quarterly cumulative 2026 estimate; idx 0..3 -> B..E."""
    return ref(FACT, f"{'BCDE'[idx]}{fx_obj.qrow[key]}")


def fxp(fx_obj: Facts, prod: str, col: str) -> str:
    return ref(FACT, f"{col}{fx_obj.by_product[prod]['row']}")


# ----------------------------------------------------------------------------------------------
# Assumptions 2027
# ----------------------------------------------------------------------------------------------
HC_FORM_2027 = 172.0  # the average headcount of 2027 in the form of 08.12.2026 (лист «ТЭП (2)», F54) — before the revision
HC_TOTAL_2027 = 165.0  # the average headcount of 2027 after the revision of 13.12.2026 (see HC_REVISION)
HC_REVISION = ("Пересмотрена 13.12.2026 по предложению ведущего экономиста филиала: в форме от 08.12.2026 — 172 чел., старт с января — "
               "166,3 против 154,7 по факту за 11 месяцев 2026 года (октябрь–ноябрь — около 160 в месяц)")
HC_PATH = [175.7, 176.3, 176.9, 181.3, 182.3, 183.3, 183.4, 184.1, 184.8, 184.5, 184.1, 183.7]  # the shape of the monthly path
REV_EMP_MIN = 1.02  # the revenue per a worker of 2027: the lowest allowed share of the estimate of 2026 (the condition of the approval)
WAGE_BASE = [[3020, 3050, 3080], [3160, 3190, 3220], [3280, 3315, 3350], [3470, 3500, 3530]]
WAGE_TARGET_CUM = [3050.0, 3120.0, 3185.0, 3264.0]
MATERIAL_SEASON_2026 = [1397, 1297, 1309, 1260, 1360, 2361, 4653, 4342, 3587, 2457, 1508, 2760]


def headcount_path(total: float = None) -> list[float]:
    """The monthly average headcount of 2027: the shape of HC_PATH (hiring for the seasonal field works from April, the maximum
    in September) scaled so that the average of the year is `total` (HC_TOTAL_2027 by default)."""
    total = HC_TOTAL_2027 if total is None else total
    path = [round(x * total * 12 / sum(HC_PATH), 1) for x in HC_PATH]
    path[-1] = round(total * 12 - sum(path[:-1]), 1)  # the average of the year is exactly the total
    return path


HC_2027 = headcount_path()


def calibrate_wages(hc: list[float] = None) -> list[float]:
    """Monthly wages so that the fund-based cumulative average equals the target each quarter (for the monthly headcount `hc`)."""
    hc = HC_2027 if hc is None else hc
    wages: list[float] = []
    cum_fund = 0.0
    for qi in range(4):
        idx = list(range(qi * 3, qi * 3 + 3))
        hc_cum = sum(hc[: 3 * (qi + 1)])
        need_total = WAGE_TARGET_CUM[qi] * hc_cum / 1000
        need_q = need_total - cum_fund
        base_q = sum(hc[i] * WAGE_BASE[qi][i % 3] / 1000 for i in idx)
        lam = need_q / base_q
        for i in idx:
            w = round(WAGE_BASE[qi][i % 3] * lam, 1)
            wages.append(w)
            cum_fund += hc[i] * w / 1000
    return wages


def payroll_fund(hc: list[float] = None) -> float:
    """The payroll fund of the staff of the year, thousand rubles: the monthly headcount x the calibrated wage."""
    hc = HC_2027 if hc is None else hc
    return sum(h * w for h, w in zip(hc, calibrate_wages(hc))) / 1000


def rev_emp_rate(total: float = None) -> float:
    """The revenue per a worker of 2027 as a percentage of the estimate of 2026 (105,0 in the form); the condition of the
    approval: not below 100 % — at least REV_EMP_MIN with a margin. `total` is the average headcount of the year."""
    total = HC_TOTAL_2027 if total is None else total
    return REV_2027 / total / fact_value("rev_emp") * 100


# net-profit bridge by quarter (thousand rub): state subsidies are the balancing item
BRIDGE = {
    "smeta": (140.0, 116.0, 147.0, 172.0),      # расходы по смете потребления: год 575 (+19 % к плану 2026 — 481,7)
    "inv_inc": (5.0, 5.0, 5.0, 5.0),            # доходы от продажи ОС: год 20 (план 2026: 16)
    "inv_exp": (10.0, 10.0, 30.0, 143.0),       # потери от выбытия ОС и падеж: год 183 (уровень плана 2026)
    "lease_sub": (150.0, 158.0, 100.0, 143.0),  # субсидия на возмещение лизинговых платежей: год 551 (план 2026)
    "lease_pay": (186.0, 186.0, 286.0, 333.0),  # лизинговые платежи: год 991 (план 2026)
    "interest": (1.0, 1.0, 1.0, 1.0),           # расходы на проценты: год 4 (план 2026: 3,4)
}
NET_TOTAL_2027 = 304.0  # net profit of the plan (the form, «ТЭП (2)»)
VA_TOTAL_2027 = 4780.0  # value added of the plan (the form)
VP_2027 = {"total": 23094.07, "crop": 8895.03, "liv": 14199.04}  # gross output in comparable prices (the form)
HELP_TOTAL_2027 = 13664.0  # the funds allocated to the branch by the parent company (the form: «объём средств, выделенных РУПами»)
# The quarterly paths are derived — the form holds the year figures only (the decision of the customer: the year must not change,
# the quarters are ours to split): the net profit follows the cumulative profit from sales of the plan, the value added per a
# worker keeps the seasonality of the estimate of 2026.
NET_PATH_CELLS = ("E46", "L47", "P47", "T47")  # ПЛАН РЕАЛИЗ 7.7: the profit from sales, January–March / June / September / December


def net_path(profit_cum) -> list:
    """The net profit cumulative by quarter (the last figure is the year of the form) through the cumulative profit from sales."""
    return [round(NET_TOTAL_2027 * p / profit_cum[3], 1) for p in profit_cum[:3]] + [NET_TOTAL_2027]


def va_emp_path(va_emp_2026) -> list:
    """The value added per a worker cumulative by quarter: the seasonality of the estimate of 2026 at the level of the form."""
    year = VA_TOTAL_2027 / HC_TOTAL_2027
    return [round(x * year / va_emp_2026[3], 1) for x in va_emp_2026[:3]] + [year]


HC_Q_CUM = [round(sum(HC_2027[: 3 * k]) / (3 * k), 1) for k in (1, 2, 3, 4)]  # the cumulative averages of the path
REV_EMP_Q_CUM = [0, 0, 0, 0]  # placeholders: the sheet calculates revenue / headcount
INVEST_MONTH = [992.6667, 992.6667, 992.6667, 992.6667, 992.6666, 1242.6667, 992.6667, 992.6667, 992.6667, 992.6667, 992.6666, 1242.6667]


class Asm:
    """Registry of cell references on К_ДОПУЩЕНИЯ 2027."""

    def __init__(self):
        self.row: dict[str, int] = {}

    def a(self, key: str) -> str:
        return ref(ASM, f"$C${self.row[key]}")

    def q(self, key: str, idx: int) -> str:
        """Quarterly columns C..F (idx 0..3)."""
        return ref(ASM, f"${'CDEF'[idx]}${self.row[key]}")

    def m(self, key: str, idx: int) -> str:
        """Monthly columns C..N (idx 0..11)."""
        return ref(ASM, f"${col_shift('C', idx)}${self.row[key]}")

    def f(self, key: str, year: int) -> str:
        """A production indicator of the form (the block 1a): the column C = the estimate of 2026, D = the plan of 2027."""
        return ref(ASM, f"{'$C$' if year == 2026 else '$D$'}{self.row['form_' + key]}")


def _section(ws, r: int, title: str) -> int:
    ws[f"B{r}"] = title
    ws[f"B{r}"].font = Font(name="Times New Roman", size=11, bold=True, color="FF1F4E79")
    return r + 1


def _scalar(ws, r: int, label: str, value, unit: str, note: str, fmt: str = "#,##0.00"):
    ws[f"B{r}"], ws[f"C{r}"], ws[f"D{r}"], ws[f"F{r}"] = label, value, unit, note
    style_cell(ws, f"B{r}", align="left")
    style_cell(ws, f"C{r}", fmt, fill=("FFFFF2CC" if not (isinstance(value, str) and value.startswith("=")) else None))
    style_cell(ws, f"D{r}")
    ws[f"F{r}"].font = Font(name="Times New Roman", size=9, italic=True)
    ws[f"F{r}"].alignment = Alignment(horizontal="left", vertical="center")
    return r + 1


def _month_header(ws, r: int, first: str = "C", total_col: str = "O", unit_col: str = "P") -> int:
    for i in range(12):
        col = col_shift(first, i)
        ws[f"{col}{r}"] = MONTHS_RU[i]
        style_header(ws, f"{col}{r}")
    ws[f"{total_col}{r}"] = "Итого 2027"
    ws[f"{unit_col}{r}"] = "Ед. изм."
    style_header(ws, f"{total_col}{r}")
    style_header(ws, f"{unit_col}{r}")
    return r + 1


def build_assumptions(wb, fx_obj: Facts) -> Asm:
    a = Asm()
    ws = new_sheet(wb, ASM, tab_color="FF70AD47")
    ws.column_dimensions["B"].width = 58
    ws.column_dimensions["D"].width = 13
    ws.column_dimensions["O"].width = 13
    ws.column_dimensions["P"].width = 14
    ws["A1"] = "Допущения и параметры бизнес-плана 2027 (жёлтые ячейки — вводимые значения, остальные — расчёт)"
    ws["A1"].font = Font(name="Times New Roman", size=12, bold=True)
    r = 3

    # ---- 1. control figures
    r = _section(ws, r, "1. Контрольные цифры 2027 года (форма сх 2026–2030, лист «ТЭП (2)»; план реализации и себестоимости по видам продукции)")
    items = [
        ("rev_total", "Выручка от реализации с НДС", f"={ref(CALC_REV, 'Y29')}/1000", "тыс. руб.", "План реализации по видам продукции (лист «ВЫРУЧКА 2027»), итог с НДС"),
        ("cost_total", "Себестоимость реализованной продукции", f"={ref(CALC_COST, 'Y19')}/1000", "тыс. руб.", "План себестоимости по видам продукции (лист «СЕБЕСТОИМОСТЬ 2027»), итог"),
        ("vat_total", "Налоги с выручки (НДС)", None, "тыс. руб.", "Выручка с НДС минус выручка без НДС"),
        ("profit_total", "Прибыль от реализации", None, "тыс. руб.", "Выручка − НДС − себестоимость"),
        ("net_total", "Чистая прибыль (цель)", NET_TOTAL_2027, "тыс. руб.", FORM + ", 2027 план"),
        ("wage_total", "Среднемесячная заработная плата (цель)", 3264.0, "руб.", FORM + ", 2027 план"),
        ("hc_total", "Среднесписочная численность (цель)", HC_TOTAL_2027, "чел.", HC_REVISION),
        ("rev_emp", "Выручка на 1 работающего (цель)", None, "тыс. руб./чел.",
         "Расчёт: выручка / численность; условие согласования — не ниже оценки 2026 года с запасом в пару процентов"),
        ("va_emp", "Добавленная стоимость на 1 работающего (цель)", VA_TOTAL_2027 / HC_TOTAL_2027, "тыс. руб./чел.",
         f"{FORM} (численность — после пересмотра 13.12.2026): добавленная стоимость 4 780 тыс. руб. на {HC_TOTAL_2027:.0f} чел.; "
         f"в форме от 08.12.2026 — на {HC_FORM_2027:.0f} чел."),
        ("vp_comp", "Валовая продукция в сопоставимых ценах (форма сх)", VP_2027["total"], "тыс. руб.", FORM + ", 2027 план"),
        ("vp_comp_crop", "  в т.ч. растениеводство", VP_2027["crop"], "тыс. руб.", FORM + ", 2027 план"),
        ("vp_comp_liv", "  в т.ч. животноводство", VP_2027["liv"], "тыс. руб.", FORM + ", 2027 план"),
        ("invest_total", "Инвестиции в основной капитал с НДС", 12412, "тыс. руб.", "План инвестиций 2027 года: 10 512 + 1 400 + 500"),
        ("invest_own", "  в т.ч. собственные средства", 6012, "тыс. руб.", "План инвестиций 2027 года"),
        ("invest_other", "  в т.ч. прочие источники (лизинг)", 6400, "тыс. руб.", "План инвестиций 2027 года"),
        ("cash_start", "Остаток денежных средств на начало 2027 г.", 88.6, "тыс. руб.", "Остаток денежных средств на конец 2026 г. (оценка)"),
        ("help_total", "Средства, выделенные филиалу (финансовая помощь), год", HELP_TOTAL_2027, "тыс. руб.",
         FORM + ": объём средств, выделенных РУПами, 2027 план"),
    ]
    for key, label, val, unit, note in items:
        r = _scalar(ws, r, label, val, unit, note)
        a.row[key] = r - 1
    ws[f"C{a.row['vat_total']}"] = f"={a.a('rev_total')}-{ref(CALC_REV, 'Y28')}/1000"
    ws[f"C{a.row['profit_total']}"] = f"={a.a('rev_total')}-{a.a('vat_total')}-{a.a('cost_total')}"
    ws[f"C{a.row['rev_emp']}"] = f"={a.a('rev_total')}/{a.a('hc_total')}"
    r += 1
    for col, txt in zip("BCDEF", ("Целевые показатели нарастающим итогом", "январь-март", "январь-июнь", "январь-сентябрь", "январь-декабрь")):
        ws[f"{col}{r}"] = txt
        style_header(ws, f"{col}{r}")
    r += 1
    # the net profit by quarter: the shares of the cumulative profit from sales of the plan (the subsidies bring every quarter
    # up to them); the year is the figure of the form
    ws[f"B{r}"] = "Чистая прибыль"
    style_cell(ws, f"B{r}", align="left")
    net_formulas = [f"=ROUND({a.a('net_total')}*{ref(PLAN77, c)}/{ref(PLAN77, NET_PATH_CELLS[3])},1)" for c in NET_PATH_CELLS[:3]] \
        + [f"={a.a('net_total')}"]
    for col, f in zip("CDEF", net_formulas):
        ws[f"{col}{r}"] = f
        style_cell(ws, f"{col}{r}", "0.0")
    a.row["net_q"] = r
    r += 1
    for key, label, vals in (("wage_q", "Среднемесячная заработная плата, руб.", WAGE_TARGET_CUM),
                             ("hc_q", "Среднесписочная численность, чел.", HC_Q_CUM),
                             ("rev_emp_q", "Выручка на 1 работающего, тыс. руб./чел.", REV_EMP_Q_CUM)):
        ws[f"B{r}"] = label
        style_cell(ws, f"B{r}", align="left")
        for col, v in zip("CDEF", vals):
            ws[f"{col}{r}"] = v
            style_cell(ws, f"{col}{r}", "0.0", fill="FFFFF2CC")
        a.row[key] = r
        r += 1
    # the value added per a worker by quarter: the seasonality of the estimate of 2026 (each period grows by the same rate)
    ws[f"B{r}"] = "Добавленная стоимость на 1 работающего, тыс. руб./чел."
    style_cell(ws, f"B{r}", align="left")
    va_formulas = [f"=ROUND({fxq(fx_obj, 'va_emp', i)}*{a.a('va_emp')}/{fxq(fx_obj, 'va_emp', 3)},1)" for i in range(3)] \
        + [f"={a.a('va_emp')}"]
    for col, f in zip("CDEF", va_formulas):
        ws[f"{col}{r}"] = f
        style_cell(ws, f"{col}{r}", "0.0")
    a.row["va_emp_q"] = r
    r += 1
    ws[f"B{r}"] = ("Квартальные значения чистой прибыли и добавленной стоимости на 1 работающего — расчётные: прибыль — в долях "
                   "нарастающей прибыли от реализации плана (таблица 7.7), добавленная стоимость — по сезонности оценки 2026 года; "
                   "год — по форме сх.")
    ws[f"B{r}"].font = Font(name="Times New Roman", size=9, italic=True)
    for i, col in enumerate("CDEF"):  # the revenue per a worker follows the headcount: cumulative revenue / cumulative headcount
        ws[f"{col}{a.row['rev_emp_q']}"] = f"=SUM({','.join(ref(CALC_REV, f'{c}29') for c in CALC_MONTH_COL[: 3 * (i + 1)])})/1000/{col}{a.row['hc_q']}"
    r += 1
    # ---- 1a. the production indicators of the form: the summary forms 6.8 and ТАБЛИЦА 13 follow them (C = 2026, D = 2027)
    r = _section(ws, r, "1а. Производственные показатели " + FORM + ": оценка 2026 года и план 2027 года")
    for col, txt in zip("BCDE", ("Показатель", "2026 год (оценка)", "2027 год (план)", "Ед. изм.")):
        ws[f"{col}{r}"] = txt
        style_header(ws, f"{col}{r}")
    r += 1
    for key, label, v26, v27, unit, fmt in FORM_ROWS:
        ws[f"B{r}"], ws[f"C{r}"], ws[f"D{r}"], ws[f"E{r}"] = label, v26, v27, unit
        style_cell(ws, f"B{r}", align="left")
        for col in "CD":
            style_cell(ws, f"{col}{r}", fmt, fill="FFFFF2CC")
        style_cell(ws, f"E{r}")
        a.row["form_" + key] = r
        r += 1
    r += 1
    # the indices of the comparable prices of 2027 by industry: they bring the gross output by product (the quantity of the
    # programme x the price) to the gross output of the form by industry; ВП2026 and table 13 use them
    from .common import q as sheet_name  # the name `q` is a loop variable further in this function
    from .summary import VP, VP_CROPS, VP_LIV, VP_OTHER_SHARE
    vpq = sheet_name(VP)
    cr = f"{vpq}!$J${VP_CROPS[0]}:$J${VP_CROPS[-1]},{vpq}!$B${VP_CROPS[0]}:$B${VP_CROPS[-1]}"
    lv = f"{vpq}!$J${VP_LIV[0]}:$J${VP_LIV[1]},{vpq}!$B${VP_LIV[0]}:$B${VP_LIV[1]}"
    for key, label, f, note in (
            ("vp_idx_crop", "Индекс сопоставимых цен растениеводства 2027 (валовая продукция отрасли — по форме сх)",
             f"={a.a('vp_comp_crop')}*1000/SUMPRODUCT({cr})", "Валовая продукция 2027 по культурам: количество x цена x индекс"),
            ("vp_idx_liv", "Индекс сопоставимых цен животноводства 2027 (валовая продукция отрасли — по форме сх)",
             f"={a.a('vp_comp_liv')}/(1+{VP_OTHER_SHARE})*1000/SUMPRODUCT({lv})",
             "Валовая продукция 2027 по видам: количество x цена x индекс; прочая продукция — 1,6 %")):
        r = _scalar(ws, r, label, f, "доли", note, fmt="0.0000")
        a.row[key] = r - 1
    r += 1

    # ---- 2. prices and VAT
    r = _section(ws, r, "2. Цены реализации 2027 года без НДС и ставки НДС")
    for key, label, val, note in (
        ("p_milk", "Молоко, за 1 т зачётного веса", f"={ref(CALC_REV, 'Y7')}", "План реализации, табл. 22 филиала"),
        ("p_meat", "КРС (мясо), за 1 т", f"={ref(CALC_REV, 'Y12')}", "План реализации, табл. 22 филиала"),
        ("p_rapeseed", "Рапс, за 1 т", f"={ref(CALC_REV, 'Y17')}", "План реализации, табл. 10"),
        ("p_wheat", "Пшеница, за 1 т", f"={ref('ЦЕНЫ РАСТЕНИЕВОДСТВО 10', 'F8')}*1000", "Табл. 10"),
        ("p_triticale", "Тритикале, за 1 т", f"={ref('ЦЕНЫ РАСТЕНИЕВОДСТВО 10', 'F10')}*1000", "Табл. 10"),
        ("p_soya", "Соя, за 1 т", f"={ref('ЦЕНЫ РАСТЕНИЕВОДСТВО 10', 'F17')}*1000", "Табл. 10"),
    ):
        r = _scalar(ws, r, label, val, "руб./т", note, fmt="#,##0.00")
        a.row[key] = r - 1
    for key, label, val, note in (
        ("v_liv", "Ставка НДС: молоко, КРС", 0.10, "План реализации"),
        ("v_rapeseed", "Ставка НДС: рапс", 0.10, "План реализации"),
        ("v_grains", "Ставка НДС: зерновые и соя", 0.10, "План реализации"),
        ("v_other", "Ставка НДС: работы и услуги (прочая выручка)", 0.20, "План реализации"),
        ("fat", "Жирность молока плановая", 0.039, "МОЛОКО 19"),
        ("fat_base", "Базисная жирность", 0.036, "План реализации"),
    ):
        r = _scalar(ws, r, label, val, "доля", note, fmt="0.0%")
        a.row[key] = r - 1
    r += 1

    # ---- 3. grains split
    r = _section(ws, r, "3. Разбивка группы «ЗЕРНОВЫЕ» плана реализации (1 915 т × 528,5 руб/т) по культурам")
    ws[f"B{r}"] = ("Проверка: 340 т × 1 150 + 900 т × 450 + 675 т × 320 = 1 012,0 тыс. руб. против 1 012,08 по плану реализации "
                   "(разница 0,08 — округление средней цены группы)")
    ws[f"B{r}"].font = Font(name="Times New Roman", size=9, italic=True)
    r += 1
    for key, label, tons, price_key in (("w_wheat", "Пшеница", 900, "p_wheat"), ("w_triticale", "Тритикале", 675, "p_triticale"),
                                        ("w_soya", "Соя", 340, "p_soya")):
        r = _scalar(ws, r, f"{label}: объём реализации", tons, "т", "Объём после доработки по РАСТЕНИЕВОДСТВО 4 (соя — 340 т)", fmt="0.0")
        a.row[key] = r - 1
        r = _scalar(ws, r, f"{label}: выручка без НДС", f"={a.a(key)}*{a.a(price_key)}/1000", "тыс. руб.", "Объём × цена табл. 10")
        a.row[key + "_rev"] = r - 1
    r = _scalar(ws, r, "Итого зерновые и соя: выручка без НДС", f"={a.a('w_wheat_rev')}+{a.a('w_triticale_rev')}+{a.a('w_soya_rev')}", "тыс. руб.", "")
    a.row["w_total_rev"] = r - 1
    r = _scalar(ws, r, "Итого зерновые и соя по плану реализации: выручка без НДС", f"={ref(CALC_REV, 'Y24')}/1000", "тыс. руб.", "Лист «ВЫРУЧКА 2027»")
    a.row["w_calc_rev"] = r - 1
    r = _scalar(ws, r, "Отклонение от плана реализации", f"={a.a('w_total_rev')}-{a.a('w_calc_rev')}", "тыс. руб.", "Допуск 0,1 тыс. руб.")
    a.row["w_dev"] = r - 1
    for key, src in (("sh_wheat", "w_wheat_rev"), ("sh_triticale", "w_triticale_rev"), ("sh_soya", "w_soya_rev")):
        r = _scalar(ws, r, f"Доля в выручке группы: {src.split('_')[1]}", f"={a.a(src)}/{a.a('w_total_rev')}", "доля", "", fmt="0.0000")
        a.row[key] = r - 1
    r = _scalar(ws, r, "Себестоимость зерновых по плану себестоимости", f"={ref(CALC_COST, 'Y17')}/1000", "тыс. руб.", "Лист «СЕБЕСТОИМОСТЬ 2027»")
    a.row["w_cost_total"] = r - 1
    for key, sh, q in (("c_wheat", "sh_wheat", "w_wheat"), ("c_triticale", "sh_triticale", "w_triticale"), ("c_soya", "sh_soya", "w_soya")):
        r = _scalar(ws, r, f"Себестоимость 1 т: {q[2:]} (распределение затрат группы пропорционально выручке)",
                    f"={a.a('w_cost_total')}*{a.a(sh)}/{a.a(q)}*1000", "руб./т", "", fmt="#,##0.00")
        a.row[key] = r - 1
    for key, label, src in (("c_milk_z", "Себестоимость молока за 1 т зачётного веса (план себестоимости)", f"={ref(CALC_COST, 'Y7')}"),
                            ("c_milk", "Себестоимость молока за 1 т физического веса", None),
                            ("c_meat", "Себестоимость КРС за 1 т (среднегодовая, план себестоимости)", f"={ref(CALC_COST, 'Y10')}"),
                            ("c_rapeseed", "Себестоимость рапса за 1 т (план себестоимости)", f"={ref(CALC_COST, 'Y13')}")):
        r = _scalar(ws, r, label, src, "руб./т", "Лист «СЕБЕСТОИМОСТЬ 2027»", fmt="#,##0.00")
        a.row[key] = r - 1
    ws[f"C{a.row['c_milk']}"] = f"={a.a('c_milk_z')}*{a.a('fat')}/{a.a('fat_base')}"
    r += 1

    # ---- 4. account 26
    r = _section(ws, r, "4. Расходы по организации и управлению (счёт 26) — справочно, входят в себестоимость реализованной продукции")
    r = _scalar(ws, r, "Счёт 26, 2026 оценка", f"={fx(fx_obj, 'acc26')}", "тыс. руб.", "ПРОГРАММА РЕАЛИЗАЦИИ 23")
    a.row["acc26_2026"] = r - 1
    r = _scalar(ws, r, "Счёт 26, 2027 план", 538.0, "тыс. руб.", "Уровень плана 2026 (538); +10 % к оценке — пропорционально росту оплаты труда")
    a.row["acc26"] = r - 1
    r = _scalar(ws, r, "Счёт 26 в месяц", f"={a.a('acc26')}/12", "тыс. руб.", "")
    a.row["acc26_m"] = r - 1
    r += 1

    # ---- 5. labour (monthly table)
    r = _section(ws, r, "5. Труд и заработная плата по месяцам (численность и заработная плата — ввод; фонд — расчёт)")
    r = _month_header(ws, r)
    wages = calibrate_wages()
    labour_rows = {}
    for key, label, vals, fmt in (("hc", "Среднесписочная численность, чел.", HC_2027, "0.0"),
                                  ("wage", "Среднемесячная заработная плата, руб.", wages, "0.0")):
        ws[f"B{r}"] = label
        style_cell(ws, f"B{r}", align="left")
        for i, v in enumerate(vals):
            col = col_shift("C", i)
            ws[f"{col}{r}"] = v
            style_cell(ws, f"{col}{r}", fmt, fill="FFFFF2CC")
        labour_rows[key] = r
        a.row[key] = r
        r += 1
    for key, label, formula_tpl, fmt in (
        ("fund", "Фонд оплаты труда списочного состава, тыс. руб.", "={hc}*{wage}/1000", "0.00"),
        ("contract", "Договорники и внешние совместители, тыс. руб.", "=7", "0.00"),
        ("fund_all", "Фонд оплаты труда всего, тыс. руб.", "={fund}+{contract}", "0.00"),
        ("contrib", "Отчисления на социальные нужды (31 %), тыс. руб.", "={fund_all}*{rate}", "0.00"),
        ("acc26", "Счёт 26, тыс. руб.", "={acc26m}", "0.00"),
    ):
        ws[f"B{r}"] = label
        style_cell(ws, f"B{r}", align="left")
        for i in range(12):
            col = col_shift("C", i)
            fml = formula_tpl.format(hc=f"{col}{labour_rows['hc']}", wage=f"{col}{labour_rows['wage']}",
                                     fund=f"{col}{r - 2}" if key == "fund_all" else "", contract=f"{col}{r - 1}" if key == "fund_all" else "",
                                     fund_all=f"{col}{r - 1}" if key == "contrib" else "",
                                     rate=0.31, acc26m=a.a("acc26_m"))
            ws[f"{col}{r}"] = fml
            style_cell(ws, f"{col}{r}", fmt)
        ws[f"O{r}"] = f"=SUM(C{r}:N{r})"
        style_cell(ws, f"O{r}", fmt, bold=True, fill="FFEDEDED")
        a.row[key + "_m"] = r
        r += 1
    ws[f"P{a.row['hc']}"] = "чел."
    ws[f"P{a.row['wage']}"] = "руб."
    for k in ("fund_m", "contract_m", "fund_all_m", "contrib_m", "acc26_m"):
        ws[f"P{a.row[k]}"] = "тыс. руб."
    # checks: cumulative averages vs targets
    ws[f"B{r}"] = "Контроль: среднемесячная заработная плата нарастающим итогом, руб. (фонд / численность)"
    ws[f"B{r + 1}"] = "Контроль: среднесписочная численность нарастающим итогом, чел."
    for i in range(12):
        col = col_shift("C", i)
        first = "C"
        hc_row = a.row['hc']
        ws[f"{col}{r}"] = f"=SUM(${first}${a.row['fund_m']}:{col}{a.row['fund_m']})/SUM(${first}${hc_row}:{col}{hc_row})*1000"
        ws[f"{col}{r + 1}"] = f"=AVERAGE(${first}${hc_row}:{col}{hc_row})"
    for rr in (r, r + 1):
        style_cell(ws, f"B{rr}", align="left")
        for i in range(12):
            style_cell(ws, f"{col_shift('C', i)}{rr}", "0.00", fill="FFE2EFDA")
    a.row["wage_chk"] = r
    a.row["hc_chk"] = r + 1
    r += 2
    ws[f"B{r}"] = "Контроль: отклонение от целей по кварталам (ЗП, руб. / численность, чел.)"
    style_cell(ws, f"B{r}", align="left")
    for i, col in enumerate("EHKN"):
        ws[f"{col}{r}"] = f"={col}{a.row['wage_chk']}-{a.q('wage_q', i)}"
        ws[f"{col}{r}"].number_format = "0.00"
        ws[f"{col}{r}"].fill = PatternFill("solid", fgColor="FFE2EFDA")
    for i, col in enumerate("EHKN"):
        ws[f"{col}{r + 1}"] = f"={col}{a.row['hc_chk']}-{a.q('hc_q', i)}"
        ws[f"{col}{r + 1}"].number_format = "0.00"
        ws[f"{col}{r + 1}"].fill = PatternFill("solid", fgColor="FFE2EFDA")
    style_cell(ws, f"B{r + 1}", align="left")
    r += 3

    # ---- 6. net profit bridge
    r = _section(ws, r, "6. Мост «прибыль от реализации → чистая прибыль» по кварталам (доходы от дотаций — балансирующая статья)")
    for col, txt in zip("BCDEF", ("Показатель", "I квартал", "II квартал", "III квартал", "IV квартал")):
        ws[f"{col}{r}"] = txt
        style_header(ws, f"{col}{r}")
    ws[f"G{r}"] = "Год"
    style_header(ws, f"G{r}")
    r += 1
    for key, label, note in (("br_profit", "Прибыль от реализации (план реализации 7.7)", ""),
                             ("br_net", "Чистая прибыль (цель, прирост за квартал)", FORM),
                             ("br_other", "Результат прочей деятельности (не от реализации)", "Чистая прибыль − прибыль от реализации"),
                             ("smeta", "  расходы по смете потребления (прочие расходы текущей деятельности)", "Год 575 — 119 % к плану 2026"),
                             ("inv_inc", "  доходы от продажи основных средств", "Год 20 (план 2026: 16)"),
                             ("inv_exp", "  расходы по выбытию ОС и падеж", "Год 183 (план 2026: 183)"),
                             ("lease_sub", "  субсидия на возмещение лизинговых платежей", "Год 551 (план 2026: 551)"),
                             ("lease_pay", "  лизинговые платежи", "Год 991 (план 2026: 991)"),
                             ("interest", "  расходы на проценты по кредитам", "Год 4 (план 2026: 3,4)"),
                             ("subsidy", "  доходы от государственных дотаций (баланс)", "Добирается до целевой чистой прибыли")):
        ws[f"B{r}"] = label
        style_cell(ws, f"B{r}", align="left")
        a.row[key] = r
        r += 1
    pr, nt, ot, sm, ii, ie, ls, lp, it, sub = (a.row[k] for k in ("br_profit", "br_net", "br_other", "smeta", "inv_inc", "inv_exp",
                                                                  "lease_sub", "lease_pay", "interest", "subsidy"))
    cum77 = ("E46", "L47", "P47", "T47")  # cumulative sales profit of the monthly plan (form 7.7)
    for i, col in enumerate("CDEF"):
        prev_p = "0" if i == 0 else ref(PLAN77, cum77[i - 1])
        ws[f"{col}{pr}"] = f"={ref(PLAN77, cum77[i])}-{prev_p}"
        ws[f"{col}{nt}"] = f"={a.q('net_q', i)}-{a.q('net_q', i - 1) if i else '0'}"
        ws[f"{col}{ot}"] = f"={col}{nt}-{col}{pr}"
        for key_row, vals in ((sm, BRIDGE["smeta"]), (ii, BRIDGE["inv_inc"]), (ie, BRIDGE["inv_exp"]),
                              (ls, BRIDGE["lease_sub"]), (lp, BRIDGE["lease_pay"]), (it, BRIDGE["interest"])):
            ws[f"{col}{key_row}"] = vals[i]
        ws[f"{col}{sub}"] = f"={col}{ot}+{col}{sm}-{col}{ii}+{col}{ie}-{col}{ls}+{col}{lp}+{col}{it}"
    for rr in (pr, nt, ot, sm, ii, ie, ls, lp, it, sub):
        ws[f"G{rr}"] = f"=SUM(C{rr}:F{rr})"
        for col in "CDEFG":
            style_cell(ws, f"{col}{rr}", "0.00", fill=("FFFFF2CC" if rr in (sm, ii, ie, ls, lp, it) else None))
    ws[f"B{r}"] = "Контроль: чистая прибыль нарастающим итогом (цель)"
    for i, col in enumerate("CDEF"):
        ws[f"{col}{r}"] = f"={a.q('net_q', i)}"
        style_cell(ws, f"{col}{r}", "0.0", fill="FFE2EFDA")
    r += 2

    # ---- 7. cost budget
    r = _section(ws, r, "7. Затраты на производство, добавленная стоимость и валовой выпуск по месяцам")
    r = _month_header(ws, r)
    for key, label, val, unit, note in (("mat_2026", "Материальные затраты 2026 оценка (+ прочие затраты)", f"={fx(fx_obj, 'mat')}", "тыс. руб.", "К_ФАКТ 2026 (ТАБЛИЦА 13)"),
                                  ("mat_idx", "Индекс роста материальных затрат 2027/2026", 1.045, "доля", "На уровне роста себестоимости реализации (107,5 %)"),
                                  ("other_cost", "Прочие затраты в составе материальных, год", 300.0, "тыс. руб.", "2026: 286"),
                                  ("depr", "Амортизация, год", 3800.0, "тыс. руб.", "2026: 3 791; ввод объектов 12.2027"),
                                  ("contrib_rate", "Отчисления на социальные нужды (доля от ФОТ)", 0.31, "доля", "Удельный вес плана 2026 (31,1 %)"),
                                  ("vp_ratio", "Объём производства / валовая продукция в действующих ценах",
                                   f"={fx(fx_obj, 'output')}/{fx(fx_obj, 'vp_cur')}", "коэфф.", "Соотношение оценки 2026"),
                                  ("vp_cur_idx", "Индекс цен валовой продукции 2027 (действующие / сопоставимые) к 2026", 1.04, "коэфф.", "Рост цен реализации 2027")):
        fmt = "0.000" if key in ("vp_ratio", "vp_cur_idx") else ("0.0%" if key in ("mat_idx", "contrib_rate") else "#,##0.00")
        r = _scalar(ws, r, label, val, unit, note, fmt=fmt)
        a.row[key] = r - 1
    r += 1
    r = _month_header(ws, r)
    season = [x / sum(MATERIAL_SEASON_2026) for x in MATERIAL_SEASON_2026]
    ws[f"B{r}"] = "Сезонность материальных затрат (доля месяца, по структуре 2026)"
    for i, s in enumerate(season):
        ws[f"{col_shift('C', i)}{r}"] = round(s, 5)
    a.row["season"] = r
    r += 1
    tot_mat = f"({a.a('mat_2026')}*{a.a('mat_idx')}-{a.a('other_cost')})"
    ws[f"B{r}"] = "Материальные затраты (без прочих), тыс. руб."
    for i in range(12):
        col = col_shift("C", i)
        ws[f"{col}{r}"] = f"={tot_mat}*{col}{a.row['season']}"
    a.row["mat_m"] = r
    r += 1
    ws[f"B{r}"] = "Добавленная стоимость за квартал (цель = цель на 1 работающего × численность), тыс. руб."
    for i, col in enumerate("CDEF"):
        ws[f"{col}{r}"] = 0  # placeholder, the formulas are written below once the row is known
    a.row["va_q"] = r
    r += 1
    ws[f"B{r}"] = "Добавленная стоимость за месяц, тыс. руб."
    for i in range(12):
        col = col_shift("C", i)
        qcol = "CDEF"[i // 3]
        ws[f"{col}{r}"] = f"={qcol}{a.row['va_q']}/3" if i % 3 != 2 else f"={qcol}{a.row['va_q']}-{col_shift('C', i - 2)}{r}-{col_shift('C', i - 1)}{r}"
    a.row["va_m"] = r
    r += 1
    for key, label, tpl, fmt in (("mat_all_m", "Материальные затраты (+ прочие), тыс. руб.", "={mat}+{other}/12", "0.00"),
                                 ("labor_m", "Оплата труда (ФОТ всего), тыс. руб.", "={fund_all}", "0.00"),
                                 ("contrib_m2", "Отчисления на социальные нужды, тыс. руб.", "={labor}*{rate}", "0.00"),
                                 ("depr_m", "Амортизация, тыс. руб.", "={depr}/12", "0.00"),
                                 ("other_m", "Прочие затраты, тыс. руб.", "={other}/12", "0.00"),
                                 ("cost_m", "Затраты на производство, всего, тыс. руб.", "={mat_all}+{labor}+{contrib}+{depr}/12", "0.00"),
                                 ("output_m", "Валовой выпуск в текущих ценах за вычетом налогов, тыс. руб.", "={mat_all}+{va}", "0.00"),
                                 ("vp_cur_m", "Валовая продукция в действующих ценах, тыс. руб.", "={output}/{ratio}", "0.00")):
        ws[f"B{r}"] = label
        style_cell(ws, f"B{r}", align="left")
        for i in range(12):
            col = col_shift("C", i)
            prev = col_shift("C", i - 1)
            # rows written earlier in this loop are resolved lazily (a placeholder row 0 when not used by the template)
            rget = lambda k: a.row.get(k, 0)
            fml = tpl.format(mat=f"{col}{a.row['mat_m']}", other=a.a("other_cost"), fund_all=a.m("fund_all_m", i),
                             labor=f"{col}{rget('labor_m')}", rate=a.a("contrib_rate"),
                             depr=a.a("depr"), mat_all=f"{col}{rget('mat_all_m')}", contrib=f"{col}{rget('contrib_m2')}",
                             va=f"{col}{a.row['va_m']}", output=f"{col}{rget('output_m')}", ratio=a.a("vp_ratio"))
            ws[f"{col}{r}"] = fml
            style_cell(ws, f"{col}{r}", fmt)
        ws[f"O{r}"] = f"=SUM(C{r}:N{r})"
        style_cell(ws, f"O{r}", fmt, bold=True, fill="FFEDEDED")
        a.row[key] = r
        r += 1
    for k in ("mat_m", "season", "va_q", "va_m"):
        for i in range(12):
            style_cell(ws, f"{col_shift('C', i)}{a.row[k]}", "0.00000" if k == "season" else "0.00",
                       fill=("FFFFF2CC" if k == "season" else None))
        if k != "season":
            ws[f"O{a.row[k]}"] = f"=SUM(C{a.row[k]}:N{a.row[k]})"
            style_cell(ws, f"O{a.row[k]}", "0.00", bold=True, fill="FFEDEDED")
        style_cell(ws, f"B{a.row[k]}", align="left")
    ws[f"C{a.row['va_q']}"] = f"={a.q('va_emp_q', 0)}*{a.q('hc_q', 0)}"
    ws[f"D{a.row['va_q']}"] = f"={a.q('va_emp_q', 1)}*{a.q('hc_q', 1)}-C{a.row['va_q']}"
    ws[f"E{a.row['va_q']}"] = f"={a.q('va_emp_q', 2)}*{a.q('hc_q', 2)}-D{a.row['va_q']}-C{a.row['va_q']}"
    ws[f"F{a.row['va_q']}"] = f"={a.q('va_emp_q', 3)}*{a.q('hc_q', 3)}-E{a.row['va_q']}-D{a.row['va_q']}-C{a.row['va_q']}"
    for col in "CDEF":
        style_cell(ws, f"{col}{a.row['va_q']}", "0.00")
    r += 1

    # ---- 8. investments
    r = _section(ws, r, "8. Инвестиции в основной капитал с НДС по месяцам (план инвестиций: 12 412 тыс. руб.)")
    r = _month_header(ws, r)
    ws[f"B{r}"] = "Инвестиции в основной капитал, тыс. руб."
    style_cell(ws, f"B{r}", align="left")
    for i, v in enumerate(INVEST_MONTH):
        col = col_shift("C", i)
        ws[f"{col}{r}"] = v
        style_cell(ws, f"{col}{r}", "0.00", fill="FFFFF2CC")
    ws[f"O{r}"] = f"=SUM(C{r}:N{r})"
    style_cell(ws, f"O{r}", "0.00", bold=True, fill="FFEDEDED")
    a.row["invest_m"] = r
    r += 1
    ws[f"B{r}"] = "Контроль: инвестиции против формы сх"
    ws[f"O{r}"] = f"=O{a.row['invest_m']}-{a.a('invest_total')}"
    style_cell(ws, f"B{r}", align="left")
    style_cell(ws, f"O{r}", "0.00", fill="FFE2EFDA")
    r += 2

    # ---- 9. receivables / payables (kept from the source plan)
    r = _section(ws, r, "9. Дебиторская и кредиторская задолженность на конец месяца, тыс. руб. (сохранены из проекта файла)")
    r = _month_header(ws, r)
    for key, label, vals in (("payables", "Кредиторская задолженность", [1390, 1340, 1280, 1190, 1110, 1020, 870, 890, 880, 840, 820, 800]),
                             ("receivables", "Дебиторская задолженность", [1080, 1050, 1030, 1000, 950, 900, 870, 830, 800, 780, 730, 700])):
        ws[f"B{r}"] = label
        style_cell(ws, f"B{r}", align="left")
        for i, v in enumerate(vals):
            col = col_shift("C", i)
            ws[f"{col}{r}"] = v
            style_cell(ws, f"{col}{r}", "#,##0", fill="FFFFF2CC")
        a.row[key + "_m"] = r
        r += 1
    r += 1

    # ---- 10. seasonality of the crop material costs (assumption: cumulative shares of the year at the end of the period)
    r = _section(ws, r, "10. Сезонность материальных затрат растениеводства — накопленная доля годовой суммы (допущение по технологиям возделывания)")
    for col, txt in zip("CDE", ("1 квартал", "1 полугодие", "9 месяцев")):
        ws[f"{col}{r}"] = txt
        style_header(ws, f"{col}{r}")
    r += 1
    for key, label, vals in (("mat_q", "Удобрения, средства защиты растений, семена", (0.25, 0.85, 0.90)),
                             ("fuel_q", "Нефтепродукты (ГСМ)", (0.15, 0.60, 0.90)),
                             ("works_q", "Работы и услуги сторонних организаций", (0.20, 0.70, 0.95)),
                             ("el_q", "Электроэнергия (расход 2027 г. по кварталам — оценка филиала: 320,3 / 212 / 266 / остальное)", (0.269, 0.481, 0.747))):
        ws[f"B{r}"] = label
        style_cell(ws, f"B{r}", align="left")
        for col, val in zip("CDE", vals):
            ws[f"{col}{r}"] = val
            style_cell(ws, f"{col}{r}", "0.000", fill="FFFFF2CC")
        a.row[key] = r
        r += 1
    ws.freeze_panes = "C3"
    return a
