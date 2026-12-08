"""Core financial tables 7.5, 7.4, 7.6, 7.7 driven by the calculator copies."""
from copy import copy

from openpyxl.cell.cell import MergedCell
from openpyxl.utils import column_index_from_string

from .common import CALC_COST, CALC_MONTH_COL, col_shift, q, ref, sign_block

REV75 = "ВЫРУЧКА ТОВАРН 7.5"
COST74 = "СЕБЕСТ ТОВАРНОЙ 7.4"
FIN76 = "ФИН ПЛАН 7.6"
PLAN77 = "ПЛАН РЕАЛИЗ 7.7"

# 7.5: visible month columns and quarter totals
M75 = ["V", "W", "X", "Z", "AA", "AB", "AD", "AE", "AF", "AH", "AI", "AJ"]
Q75 = ["Y", "AC", "AG", "AK"]
HID75 = ["H", "I", "J", "K", "L", "M", "N", "O", "P", "Q", "R", "S"]  # hidden monthly quantities
# 7.4: month columns J..X and quarter totals M, Q, U, Y
M74 = ["J", "K", "L", "N", "O", "P", "R", "S", "T", "V", "W", "X"]
Q74 = ["M", "Q", "U", "Y"]
# 7.7: month columns and quarter totals
M77 = ["F", "G", "H", "J", "K", "L", "N", "O", "P", "R", "S", "T"]
Q77 = ["E", "I", "M", "Q"]


def ensure_style(ws, addr: str, template: str) -> None:
    """Copy the style of a template cell when the target has no borders (new/empty cells)."""
    c = ws[addr]
    if c.border is None or (c.border.left.style is None and c.border.top.style is None):
        c._style = copy(ws[template]._style)


def put(ws, addr: str, value, template: str | None = None, fmt: str | None = None):
    c = ws[addr]
    if isinstance(c, MergedCell):
        raise ValueError(f"{ws.title}!{addr} is inside a merged range")
    if template:
        ensure_style(ws, addr, template)
    c.value = value
    if fmt:
        c.number_format = fmt
    return c


def fml(ws, addr: str, f: str, template: str | None = None, fmt: str | None = None):
    return put(ws, addr, f if f.startswith("=") else "=" + f, template, fmt)


def growth_column(ws, col, rows, base, plan, head, head_from, head_text, diff_rows=(), span=1):
    """Growth column of a form (the technical spec: every form has 2026, 2027 and the growth). The rows get plan / base × 100
    ('х' unless both are positive); `diff_rows` (rates) get the difference in percentage points. The header `head` is styled
    like `head_from` and, when `span` = 2, covers the second header row too."""
    ws[head]._style = copy(ws[head_from]._style)
    ws[head] = head_text
    if span == 2:
        ws.merge_cells(f"{head}:{col}{int(head[len(col):]) + 1}")
    for r in rows:
        a, b = f"{base}{r}", f"{plan}{r}"
        if r in diff_rows:
            fml(ws, f"{col}{r}", f'=IF(OR(N({a})=0,N({b})=0),"х",ROUND({b}-{a},1))', b, "+0.0;-0.0;0.0")
        else:
            fml(ws, f"{col}{r}", f'=IF(OR(N({a})<=0,N({b})<=0),"х",ROUND({b}/{a}*100,1))', b, "0.0")
    ws.column_dimensions[col].width = 11


def clear_block(ws, r1: int, c1: str, r2: int, c2: str) -> None:
    """Drop values in the block; merged ranges crossing it are removed (they would block new values)."""
    i1, i2 = column_index_from_string(c1), column_index_from_string(c2)
    for mr in list(ws.merged_cells.ranges):
        if mr.max_row >= r1 and mr.min_row <= r2 and mr.max_col >= i1 and mr.min_col <= i2:
            ws.unmerge_cells(str(mr))
    for r in range(r1, r2 + 1):
        for c in range(i1, i2 + 1):
            ws.cell(row=r, column=c).value = None


def cal(sheet: str, row: int, i: int) -> str:
    """Reference to a calculator month cell (i = 0..11)."""
    return ref(sheet, f"{CALC_MONTH_COL[i]}{row}")


def total_over(ws, r: int, cols, rows, template: str, fmt: str = "0.0") -> None:
    """Row totals: each column of `cols` = sum of the same column over `rows`."""
    for c in cols:
        fml(ws, f"{c}{r}", "=" + "+".join(f"{c}{x}" for x in rows), template, fmt)


# ----------------------------------------------------------------------------------------------
def build_75(wb, a, fx_obj):
    from .sources import fxp
    ws = wb[REV75]
    clear_block(ws, 7, "D", 29, "AK")
    clear_block(ws, 4, "AM", 39, "AQ")
    clear_block(ws, 30, "A", 39, "AK")
    ws["D4"] = "Факт 2026 года (оценка)"
    ws["U5"] = "сумма, тыс.руб.⏎(с НДС)"

    def revenue_row(r: int, qty_f: str, price_f: str, vat_key: str, month_qty: list, month_rev=None):
        fml(ws, f"G{r}", qty_f, "G8")
        fml(ws, f"T{r}", price_f, "T8", "0.00")
        for i, (hq, mc, mq) in enumerate(zip(HID75, M75, month_qty)):
            fml(ws, f"{hq}{r}", mq, "H8", "0.00")
            rev = month_rev[i] if month_rev else f"={hq}{r}*$T{r}*(1+{a.a(vat_key)})/1000"
            fml(ws, f"{mc}{r}", rev, "V8", "0.0")
        for qi, qc in enumerate(Q75):
            fml(ws, f"{qc}{r}", "=" + "+".join(f"{c}{r}" for c in M75[3 * qi: 3 * qi + 3]), "Y8", "0.0")
        fml(ws, f"U{r}", "=" + "+".join(f"{c}{r}" for c in Q75), "U8", "0.0")

    def zero_row(r: int):
        for c in HID75 + M75 + Q75:
            put(ws, f"{c}{r}", 0, "H8" if c in HID75 else "V8", "0.00" if c in HID75 else "0.0")
        put(ws, f"U{r}", 0, "U8", "0.0")

    # grains: the calculator sells one aggregated group; it is split into crops by table 10 prices
    grains = {8: ("w_wheat", "p_wheat"), 10: ("w_triticale", "p_triticale"), 13: ("w_soya", "p_soya")}
    for r, (qk, pk) in grains.items():
        month_qty = [f"=$G{r}*{cal('ВЫРУЧКА 2027', 21, i)}/{ref('ВЫРУЧКА 2027', '$Y$21')}" for i in range(12)]
        revenue_row(r, a.a(qk), a.a(pk), "v_grains", month_qty)
    for r in (9, 11, 12, 14, 16):
        zero_row(r)
    # rapeseed / milk / meat: quantities, prices and revenue (rounded price with VAT) are the calculator's
    for r, ton_row, rev_row, pk, vk in ((15, 16, 20, "p_rapeseed", "v_rapeseed"), (19, 6, 10, "p_milk", "v_liv"),
                                        (20, 11, 15, "p_meat", "v_liv")):
        month_qty = [f"={cal('ВЫРУЧКА 2027', ton_row, i)}" for i in range(12)]
        month_rev = [f"={cal('ВЫРУЧКА 2027', rev_row, i)}/1000" for i in range(12)]
        revenue_row(r, ref("ВЫРУЧКА 2027", f"Y{ton_row}"), a.a(pk), vk, month_qty, month_rev)
    for r, prod in ((19, "milk"), (20, "meat")):  # 2026 estimate columns
        fml(ws, f"D{r}", fxp(fx_obj, prod, "B"), "D8", "0.0")
        fml(ws, f"E{r}", fxp(fx_obj, prod, "C"), "E8", "0.00")
        fml(ws, f"F{r}", fxp(fx_obj, prod, "D"), "F8", "0.0")
    for r in (18, 21, 22, 24, 26, 27):
        zero_row(r)
    # works and services: calculator "ПРОЧИЕ" (20 % VAT), thousand rubles
    put(ws, "G25", "х", "G8")
    put(ws, "T25", "х", "T8")
    for i, mc in enumerate(M75):
        fml(ws, f"{mc}25", f"={cal('ВЫРУЧКА 2027', 27, i)}/1000", "V25", "0.00")
    for qi, qc in enumerate(Q75):
        fml(ws, f"{qc}25", "=" + "+".join(f"{c}25" for c in M75[3 * qi: 3 * qi + 3]), "Y25", "0.00")
    fml(ws, "U25", "=" + "+".join(f"{c}25" for c in Q75), "U25", "0.00")

    def total_row(r: int, rows, f2026: str | None):
        total_over(ws, r, HID75 + M75 + Q75, rows, "V7")
        fml(ws, f"U{r}", "=" + "+".join(f"{c}{r}" for c in Q75), "U7", "0.0")
        put(ws, f"G{r}", "х", "G7")
        put(ws, f"T{r}", "х", "T7")
        if f2026:
            fml(ws, f"F{r}", f2026, "F7", "0.0")

    total_row(7, list(range(8, 17)), fxp(fx_obj, "crops", "D"))
    total_row(17, list(range(18, 23)), f"={fxp(fx_obj, 'milk', 'D')}+{fxp(fx_obj, 'meat', 'D')}")
    total_row(23, list(range(24, 28)), fxp(fx_obj, "works", "D"))
    total_row(29, [7, 17, 23], "=F7+F17+F23")
    # helper cells kept (referenced from the yellow sheet СВОД РЕАЛИЗАЦИЯ 21!E21)
    put(ws, "AM17", "средняя цена реализации", "T17")
    put(ws, "AP17", "с НДС", "T17")
    put(ws, "AQ17", "б/НДС", "T17")
    put(ws, "AO19", "молоко", "T19")
    fml(ws, "AP19", "=U19/G19", "T19", "0.000")
    fml(ws, "AQ19", "=AP19*100/110", "T19", "0.000")
    # control block
    put(ws, "B31", "Контроль выручки по видам продукции:", "B29")
    put(ws, "B32", "выручка по плану реализации, тыс. руб. (с НДС)", "B27")
    fml(ws, "U32", f"={ref('ВЫРУЧКА 2027', 'Y29')}/1000", "U29", "0.00")
    put(ws, "B33", "отклонение таблицы 7.5 от плана реализации, тыс. руб.", "B27")
    fml(ws, "U33", "=U29-U32", "U29", "0.00")
    put(ws, "B34", "в том числе по группе «зерновые» (расчёт по ценам таблицы 10 против средней цены группы), тыс. руб.", "B27")
    fml(ws, "U34", f"={a.a('w_dev')}*(1+{a.a('v_grains')})", "U29", "0.00")
    put(ws, "B35", "рентабельность продаж 2027, %", "B27")
    fml(ws, "U35", f"={ref('ПРИБЫЛЬ ОТ РЕАЛИЗАЦИИ 2027', 'Y53')}*100", "U29", "0.0")
    sign_block(ws, 37, line_col="V")
    ws.print_area = f"{q(REV75)}!$A$1:$AK$39"
    return ws


# ----------------------------------------------------------------------------------------------
def build_74(wb, a, fx_obj):
    from .sources import fxp
    ws = wb[COST74]
    clear_block(ws, 7, "D", 36, "AG")
    ws["D4"] = "Факт 2026 года (оценка)"

    def cost_row(r: int, qty_f, unit_f, month_cost: list):
        fml(ws, f"G{r}", qty_f, "G8", "0.0")
        fml(ws, f"H{r}", unit_f, "H8", "0.00")
        for i, mc in enumerate(M74):
            fml(ws, f"{mc}{r}", month_cost[i], "J8", "0.0")
        for qi, qc in enumerate(Q74):
            fml(ws, f"{qc}{r}", "=" + "+".join(f"{c}{r}" for c in M74[3 * qi: 3 * qi + 3]), "M8", "0.0")
        fml(ws, f"I{r}", "=" + "+".join(f"{c}{r}" for c in Q74), "I8", "0.0")

    def zero_row(r: int):
        for c in M74 + Q74:
            put(ws, f"{c}{r}", 0, "J8", "0.0")
        put(ws, f"I{r}", 0, "I8", "0.0")

    grains = {8: ("w_wheat", "c_wheat"), 10: ("w_triticale", "c_triticale"), 13: ("w_soya", "c_soya")}
    for r, (qk, ck) in grains.items():
        month_cost = [f"=$G{r}*{cal('СЕБЕСТОИМОСТЬ 2027', 15, i)}/{ref('СЕБЕСТОИМОСТЬ 2027', '$Y$15')}*$H{r}/1000" for i in range(12)]
        cost_row(r, a.a(qk), a.a(ck), month_cost)
    for r in (9, 11, 12, 14, 16):
        zero_row(r)
    for r, ton_row, cost_row_calc, ck in ((15, 12, 14, "c_rapeseed"), (18, 5, 8, "c_milk"), (19, 9, 11, "c_meat")):
        month_cost = [f"={cal('СЕБЕСТОИМОСТЬ 2027', cost_row_calc, i)}/1000" for i in range(12)]
        cost_row(r, ref("СЕБЕСТОИМОСТЬ 2027", f"Y{ton_row}"), a.a(ck), month_cost)
    for r in (20, 21, 23, 24, 26):
        zero_row(r)
    put(ws, "G25", "х", "G25")
    put(ws, "H25", "х", "H25")
    for i, mc in enumerate(M74):
        fml(ws, f"{mc}25", f"={cal('СЕБЕСТОИМОСТЬ 2027', 18, i)}/1000", "J25", "0.0")
    for qi, qc in enumerate(Q74):
        fml(ws, f"{qc}25", "=" + "+".join(f"{c}25" for c in M74[3 * qi: 3 * qi + 3]), "M25", "0.0")
    fml(ws, "I25", "=" + "+".join(f"{c}25" for c in Q74), "I25", "0.0")
    # 2026 estimate columns
    fml(ws, "D18", f"={ref('СВОД РЕАЛИЗАЦИЯ 21', 'D10')}", "D8", "0.0")
    fml(ws, "E18", f"={fxp(fx_obj, 'milk', 'G')}/D18*1000", "E8", "0.00")
    fml(ws, "F18", fxp(fx_obj, "milk", "G"), "F8", "0.0")
    fml(ws, "D19", fxp(fx_obj, "meat", "B"), "D8", "0.0")
    fml(ws, "E19", f"={fxp(fx_obj, 'meat', 'G')}/D19*1000", "E8", "0.00")  # per tonne of the cost, as for milk
    fml(ws, "F19", fxp(fx_obj, "meat", "G"), "F8", "0.0")

    def total_row(r: int, rows, f2026: str | None):
        total_over(ws, r, M74 + Q74, rows, "J7")
        fml(ws, f"I{r}", "=" + "+".join(f"{c}{r}" for c in Q74), "I7", "0.0")
        put(ws, f"G{r}", "х", "G7")
        put(ws, f"H{r}", "х", "H7")
        if f2026:
            fml(ws, f"F{r}", f2026, "F7", "0.0")

    total_row(7, list(range(8, 17)), fxp(fx_obj, "crops", "G"))
    total_row(17, [18, 19, 20, 21], f"={fxp(fx_obj, 'milk', 'G')}+{fxp(fx_obj, 'meat', 'G')}")
    total_row(22, [23, 24, 25], fxp(fx_obj, "works", "G"))
    total_row(27, [7, 17, 22], "=F7+F17+F22")
    put(ws, "B29", "Контроль себестоимости по видам продукции:", "B27")
    put(ws, "B30", "себестоимость по плану себестоимости, тыс. руб.", "B26")
    fml(ws, "I30", f"={ref('СЕБЕСТОИМОСТЬ 2027', 'Y19')}/1000", "I27", "0.00")
    put(ws, "B31", "отклонение таблицы 7.4 от плана себестоимости, тыс. руб.", "B26")
    fml(ws, "I31", "=I27-I30", "I27", "0.00")
    sign_block(ws, 33, line_col="N")
    ws.print_area = f"{q(COST74)}!$A$1:$Y$35"
    return ws


# ----------------------------------------------------------------------------------------------
def build_76(wb, a):
    ws = wb[FIN76]
    clear_block(ws, 5, "A", 47, "J")
    for r in (42,):  # hidden scratch rows
        ws.row_dimensions[r].hidden = False
    ws["A1"] = "7.6. Финансовый план на 2027 год"
    ws["G3"] = "рентабель-ность продаж, %"
    ws["B4"] = "Реализация продукции, работ и услуг:"
    ws["B5"] = "Растениеводство:"
    ws["B19"], ws["B29"], ws["B37"] = "Животноводство", "Работы и услуги", "Всего"
    names = {6: "Пшеница", 7: "Рожь", 8: "Тритикале", 9: "Ячмень", 10: "Кукуруза на зерно", 11: "Соя", 12: "Лен",
             13: "Рапс", 14: "Прочие", 20: "надбавки", 21: "молоко", 22: "КРС", 23: "прочая", 24: "молодняк",
             30: 'кафе "Орхидея"', 31: "работы и услуги", 32: "сыр"}
    for r, n in names.items():
        ws[f"B{r}"] = n
    for r, n in zip((6, 7, 8, 9, 10, 11, 12, 13, 14), range(1, 10)):
        ws[f"A{r}"] = n
    ws["A19"] = 2
    ws["A29"] = 3
    ws["A4"] = 1
    for rows in ((15, 16, 17, 18), (25, 26, 27, 28), (33, 34, 35, 36), (38, 39, 40, 41)):
        for qi, r in enumerate(rows):
            ws[f"B{r}"] = f"в т.ч {qi + 1} квартал"

    def line(r: int, rev: str, cost: str, vat, tpl: str = "C6"):
        """vat: a VAT-rate key of the assumptions sheet, a formula for the tax sum or a function (row -> formula)."""
        fml(ws, f"C{r}", rev, tpl, "0.0")
        fml(ws, f"D{r}", cost, f"D{tpl[1:]}", "0.0")
        if callable(vat):
            vat = vat(r)
        if vat in ("v_liv", "v_rapeseed", "v_grains", "v_other"):
            fml(ws, f"E{r}", f"=C{r}*{a.a(vat)}/(1+{a.a(vat)})", f"E{tpl[1:]}", "0.0")
        else:
            fml(ws, f"E{r}", vat, f"E{tpl[1:]}", "0.0")
        fml(ws, f"F{r}", f"=C{r}-D{r}-E{r}", f"F{tpl[1:]}", "0.0")
        fml(ws, f"G{r}", f"=IF(C{r}=0,0,F{r}/C{r}*100)", f"G{tpl[1:]}", "0.0")

    # VAT as in the calculator: revenue with VAT − quantity x net price (works and services: 20 % inside the price)
    prod = {6: (8, 8), 8: (10, 10), 11: (13, 13), 13: (15, 15), 21: (19, 18), 22: (20, 19), 31: (25, 25)}
    for r, (r75, r74) in prod.items():
        tpl = "C21" if r in (21, 22) else "C31"
        vat = (lambda rr: "=C31-C31/1.2") if r == 31 else \
            (lambda rr, r75=r75: f"=C{rr}-{ref(REV75, f'G{r75}')}*{ref(REV75, f'T{r75}')}/1000")
        line(r, f"={ref(REV75, f'U{r75}')}", f"={ref(COST74, f'I{r74}')}", vat, tpl)
    for r in (7, 9, 10, 12, 14, 20, 23, 24, 30, 32):
        for c in "CDEFG":
            put(ws, f"{c}{r}", 0, "C6" if r < 19 else ("C21" if r < 29 else "C31"), "0.0")
    for qi, (qc, qc74) in enumerate(zip(Q75, Q74)):
        zq = Q77[qi]
        line(15 + qi, f"={ref(REV75, qc + '7')}", f"={ref(COST74, qc74 + '7')}", f"={ref(PLAN77, zq + '42')}", "C15")
        line(25 + qi, f"={ref(REV75, qc + '17')}", f"={ref(COST74, qc74 + '17')}", f"={ref(PLAN77, zq + '43')}", "C25")
        line(33 + qi, f"={ref(REV75, qc + '23')}", f"={ref(COST74, qc74 + '22')}", f"={ref(PLAN77, zq + '44')}", "C33")
        line(38 + qi, f"={ref(REV75, qc + '29')}", f"={ref(COST74, qc74 + '27')}", f"={ref(PLAN77, zq + '40')}", "C38")
    line(5, "=SUM(C6:C14)", "=SUM(D6:D14)", "=SUM(E6:E14)")
    line(19, "=SUM(C20:C24)", "=SUM(D20:D24)", "=SUM(E20:E24)", "C21")
    line(29, "=C31", "=D31", "=E31", "C31")
    line(37, "=C5+C19+C29", "=D5+D19+D29", "=E5+E19+E29")
    put(ws, "B43", "Справочно: рентабельность продаж (прибыль от реализации / выручка с НДС), %", "B37")
    fml(ws, "F43", f"=F37/C37*100", "F37", "0.0")
    sign_block(ws, 45, line_col="E")
    ws.print_area = f"{q(FIN76)}!$A$1:$G$47"
    return ws


# ----------------------------------------------------------------------------------------------
def build_77(wb, a, fx_obj):
    from .sources import fxp, fxq
    ws = wb[PLAN77]
    clear_block(ws, 5, "A", 88, "AB")
    ws["A1"] = "7.7. Помесячная расшифровка плана реализации продукции на 2027 год"
    ws["B4"], ws["C4"], ws["D4"] = "факт 2026г.⏎(оценка)", "план 2027г.", "% роста 2027г. к 2026г."
    labels = {
        6: "Растениеводство всего:", 7: "нарастающим итогом", 8: "в т.ч", 9: "Пшеница", 10: "Рожь", 11: "Тритикале",
        12: "Ячмень", 13: "Кукуруза на зерно", 14: "Соя", 15: "Лен", 16: "Рапс", 17: "Прочие",
        18: "Животноводство", 19: "нарастающим итогом", 20: "в т.ч", 21: "надбавки", 22: "молоко", 23: "прочая",
        24: "мясо", 25: "молодняк", 27: "Прочие работы и производства", 28: "нарастающим итогом", 29: "в т.ч",
        30: 'кафе "Орхидея"', 31: "работы и услуги", 32: "сыр",
        33: "Всего выручка", 34: "нарастающим итогом", 35: "Себестоимость реализованной продукции", 36: "нарастающим итогом",
        37: "продукция растениеводства", 38: "продукция животноводства", 39: "прочая продукция и услуги",
        40: "Налоги с выручки", 41: "нарастающим итогом", 42: "продукция растениеводства", 43: "продукция животноводства",
        44: "прочая продукция и услуги", 45: "в т.ч. расходы по организации и управлению (счёт 26), входят в себестоимость",
        46: "Прибыль от реализации", 47: "нарастающим итогом", 48: "продукция растениеводства",
        49: "продукция животноводства", 50: "прочая продукция и услуги",
        52: "Справочно: остаток денежных средств на начало года, тыс. руб.",
    }
    for r, txt in labels.items():
        put(ws, f"A{r}", txt, "A6")
    ws.row_dimensions[52].hidden = False

    def growth(r: int):
        guard = f'OR(N(B{r})<=0,N(C{r})<=0)' if r >= 46 else f'B{r}=0'  # profit lines: a loss or a profit of any sign has no rate
        fml(ws, f"D{r}", f'=IF({guard},"х",ROUND(C{r}/B{r}*100,1))', "D6", "0.0")

    def cum_row(r: int, src: int):
        prev = None
        for mi, mc in enumerate(M77):
            left = f"{Q77[mi // 3 - 1]}{r}" if (mi and mi % 3 == 0) else (f"{prev}{r}" if prev else None)
            fml(ws, f"{mc}{r}", f"={left}+{mc}{src}" if left else f"={mc}{src}", "F7", "0.0")
            prev = mc
        # quarter columns of a cumulative line hold the running total at the quarter end
        for qi, qc in enumerate(Q77):
            fml(ws, f"{qc}{r}", f"={M77[3 * qi + 2]}{r}", "E7", "0.0")
        fml(ws, f"C{r}", f"=T{r}", "C7", "0.0")
        put(ws, f"B{r}", "х", "B7")
        put(ws, f"D{r}", "х", "D7")

    def month_rows(r: int, expr, b2026=None, tpl="F6"):
        if b2026 is not None:
            fml(ws, f"B{r}", b2026, "B6", "0.0")
        fml(ws, f"C{r}", "=" + "+".join(f"{c}{r}" for c in Q77), "C6", "0.0")
        for mi, mc in enumerate(M77):
            fml(ws, f"{mc}{r}", expr(mi, mc), tpl, "0.0")
        for qi, qc in enumerate(Q77):
            fml(ws, f"{qc}{r}", "=" + "+".join(f"{c}{r}" for c in M77[3 * qi: 3 * qi + 3]), "E6", "0.0")
        growth(r)

    def sum_expr(rows):
        return lambda mi, mc: "=" + "+".join(f"{mc}{x}" for x in rows)

    # revenue by product (with VAT)
    rev_map = {9: 8, 10: 9, 11: 10, 12: 11, 13: 12, 14: 13, 15: 14, 16: 15, 17: 16, 22: 19, 24: 20, 31: 25}
    for r77, r75 in rev_map.items():
        month_rows(r77, lambda mi, mc, r75=r75: f"={ref(REV75, M75[mi] + str(r75))}", tpl="F9")
    month_rows(6, sum_expr(range(9, 18)), fxp(fx_obj, "crops", "D"))
    month_rows(18, lambda mi, mc: f"={mc}22+{mc}24", f"={fxp(fx_obj, 'milk', 'D')}+{fxp(fx_obj, 'meat', 'D')}")
    month_rows(27, lambda mi, mc: f"={mc}31", fxp(fx_obj, "works", "D"))
    month_rows(33, lambda mi, mc: f"={mc}6+{mc}18+{mc}27", fxq(fx_obj, "rev", 3))
    for r, src in ((7, 6), (19, 18), (28, 27), (34, 33)):
        cum_row(r, src)
    # cost
    for r77, r74 in {37: 7, 38: 17, 39: 22}.items():
        month_rows(r77, lambda mi, mc, r74=r74: f"={ref(COST74, M74[mi] + str(r74))}", tpl="F37")
    month_rows(35, sum_expr((37, 38, 39)), fxq(fx_obj, "cost", 3))
    fml(ws, "B37", fxp(fx_obj, "crops", "G"), "B35", "0.0")
    fml(ws, "B38", f"={fxp(fx_obj, 'milk', 'G')}+{fxp(fx_obj, 'meat', 'G')}", "B35", "0.0")
    fml(ws, "B39", fxp(fx_obj, "works", "G"), "B35", "0.0")
    cum_row(36, 35)
    # taxes = revenue with VAT − quantity x net price (the calculator's VAT); works and services: 20 % inside the price
    tax_groups = {42: (6, [(8, 8), (10, 10), (13, 13), (15, 15)], "crops"), 43: (18, [(19, 19), (20, 20)], "livestock")}
    for r, (src, rows75, _) in tax_groups.items():
        def net_tax(mi, mc, src=src, rows75=rows75):
            terms = "+".join(f"{ref(REV75, HID75[mi] + str(p75))}*{ref(REV75, '$T$' + str(p75))}" for _, p75 in rows75)
            return f"={mc}{src}-({terms})/1000"
        month_rows(r, net_tax, tpl="F42")
    fml(ws, "B42", fxp(fx_obj, "crops", "E"), "B42", "0.0")
    fml(ws, "B43", f"={fxp(fx_obj, 'milk', 'E')}+{fxp(fx_obj, 'meat', 'E')}", "B42", "0.0")
    month_rows(44, lambda mi, mc: f"={mc}27-{mc}27/1.2", fxp(fx_obj, "works", "E"), tpl="F42")
    month_rows(40, sum_expr((42, 43, 44)), "=B42+B43+B44")
    cum_row(41, 40)
    # account 26 (memo) and profit
    month_rows(45, lambda mi, mc: f"={a.m('acc26_m', mi)}", a.a("acc26_2026"))
    month_rows(46, lambda mi, mc: f"={mc}33-{mc}35-{mc}40", fxq(fx_obj, "profit", 3))
    cum_row(47, 46)
    month_rows(48, lambda mi, mc: f"={mc}6-{mc}37-{mc}42", fxp(fx_obj, "crops", "H"))
    month_rows(49, lambda mi, mc: f"={mc}18-{mc}38-{mc}43", f"={fxp(fx_obj, 'milk', 'H')}+{fxp(fx_obj, 'meat', 'H')}")
    month_rows(50, lambda mi, mc: f"={mc}27-{mc}39-{mc}44", fxp(fx_obj, "works", "H"))
    put(ws, "B52", "х", "B45")
    fml(ws, "C52", f"={a.a('cash_start')}", "C45", "0.0")
    put(ws, "D52", "х", "D45")
    sign_block(ws, 54, line_col="J")
    ws.print_area = f"{q(PLAN77)}!$A$1:$T$56"
    return ws
