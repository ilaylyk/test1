"""Crop programme: sales programme 11, production and cost 13, work in progress 16, product balance 17,
feed requirement, compound feed recipes and material costs.

Formulas of the branch draft refer to workbooks of previous years (`[n]Sheet!Cell`); `relink` maps them onto
the sheets of this workbook. The old workbook «табл 13» had one row more at the top and the auxiliary sheet
«вспомог растен» had other row numbers, so references are shifted as in ROW_SHIFT.
"""
import re
from copy import copy

from openpyxl.styles import Font

from .common import col_shift, q, ref, sign_block, style_cell, style_header
from .core import COST74, HID75, PLAN77, Q74, REV75, clear_block, fml, put
from .sources import fx, fxp
from .summary import VP

T11, T23 = "РЕАЛИЗАЦИЯ РАСТЕНИЕВОДСТВА 11", "ПРОГРАММА РЕАЛИЗАЦИИ ЖИВОТН. 23"
T13C, NZP, VSP, UD = ("ПРОИЗВОДСТВО И СБСТ РАСТЕН. 13", "НЕЗАВЕРШЕННОЕ ПРОИЗВОДСТВО 16", "ВСПОМОГАТЕЛЬНОЕ РАСТЕНИЕВОДСТВО",
                      "МИНЕРАЛЬНЫЕ УДОБРЕНИЯ 7")
BAL, FEED, RECIPE = "БАЛАНС ПРОДУКЦИИ РАСТЕН. 17", "РАСЧЕТ ПОТРЕБНОСТИ В КОРМАХ", "рецепт комбикорма"
MTZ12, MTZ24 = "РАСЧЕТ МТЗ + ДОРАБОТКА 12", "РАСЧЕТ МТЗ растениеводство 24"
R4, S82, S21, P18 = "РАСТЕНИЕВОДСТВО 4", "ПОТРЕБНОСТЬ В СЕМЕНАХ 8.2", "СВОД РЕАЛИЗАЦИЯ 21", "ПРИВЕС 18"
YELLOW = "FFFFFFCC"

# sheets of the previous years' workbooks -> sheets of this workbook
EXTERNAL_SHEETS = {
    "вспомог растен": VSP, "мин удобрения": UD, "табл 13": T13C, "табл 16": NZP, "растениеводство": R4,
    "54 (прибыль)": "ПРИБЫЛЬ 54", "РЕАЛИЗАЦИЯ РАСТЕНИЕВОДСТВА 11": T11, "выручка": REV75, "себест товар прод": COST74,
    "НЕЗАВЕРШЕННОЕ ПРОИЗВОДСТВО 16": NZP, "ПРОИЗВОДСТВО И СБСТ РАСТЕН. 13": T13C,
}
# (sheet with the formula, target sheet): (first row, last row, row shift of the referenced cell)
ROW_SHIFT = {(T13C, VSP): (9, 17, -1), (T13C, T13C): (9, 55, 1), (NZP, T13C): (6, 15, 1)}
EXT_REF = re.compile(r"'?\[\d+\]([^'!]+)'?!(\$?)([A-Z]+)(\$?)(\d+)")


def is_yellow(ws) -> bool:
    color = ws.sheet_properties.tabColor
    return color is not None and str(color.rgb) == YELLOW


def _mapper(sheet: str, cell_row: int):
    def repl(m):
        target = EXTERNAL_SHEETS.get(m.group(1).strip())
        if target is None:
            return m.group(0)
        r = int(m.group(5))
        first, last, shift = ROW_SHIFT.get((sheet, target), (0, 0, 0))
        if first <= cell_row <= last:
            r += shift
        return f"{q(target)}!{m.group(2)}{m.group(3)}{m.group(4)}{r}"
    return repl


def relink(wb) -> list[str]:
    """Rewrite `[n]Sheet!` references of all non-yellow sheets; returns the formulas that still point outside."""
    left = []
    for ws in wb.worksheets:
        if is_yellow(ws):
            continue
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if isinstance(v, str) and v.startswith("=") and "[" in v:
                    new = EXT_REF.sub(_mapper(ws.title, c.row), v)
                    if new != v:
                        c.value = new
                    if "[" in new:
                        left.append(f"{ws.title}!{c.coordinate}: {new}")
    return left


# ----------------------------------------------------------------------------------------------
def _label(ws, addr: str, text: str, template: str | None = None, bold: bool = False, italic: bool = False, size: int = 11):
    c = put(ws, addr, text, template)
    c.font = Font(name="Times New Roman", size=size, bold=bold, italic=italic)
    return c


def _wrap(ws, addr: str) -> None:
    c = ws[addr]
    al = copy(c.alignment)
    al.wrap_text, al.horizontal, al.vertical = True, "center", "center"
    c.alignment = al


def _programme(ws, mapping: dict, first: int, last: int, total: int):
    """Rows first..last: 2027 plan (I..L) and cumulative quarters (M..X) from forms 7.5 / 7.4.
    mapping: row of the form -> (row of 7.5, row of 7.4); other rows are zero. Revenue without VAT = quantity x net price."""
    cols = "IJKLMNOPQRSTUVWX"
    for r in range(first, last + 1):
        src = mapping.get(r)
        if src is None:
            for c in cols:
                put(ws, f"{c}{r}", 0, f"I{first}", "0.0")
            continue
        r75, r74 = src
        price = ref(REV75, f"$T${r75}")
        fml(ws, f"I{r}", f"={ref(REV75, f'G{r75}')}", f"I{first}", "0.0")
        fml(ws, f"J{r}", f"={ref(COST74, f'I{r74}')}", f"J{first}", "0.0")
        fml(ws, f"K{r}", f"=I{r}*{price}/1000", f"K{first}", "0.0")
        fml(ws, f"L{r}", f"=K{r}-J{r}", f"L{first}", "0.0")
        for qi, (qc, cc) in enumerate(zip(("M", "Q", "U"), ("N", "R", "V"))):  # quantity, cost; revenue and profit follow
            rev, prf = col_shift(qc, 2), col_shift(qc, 3)
            # the quarter columns of 7.5 / 7.4 hold the values of the quarter itself -> cumulative sums for the programme
            qty = "+".join(ref(REV75, f"{c}{r75}") for c in HID75[: 3 * qi + 3])
            fml(ws, f"{qc}{r}", f"={qty}", f"{qc}{first}", "0.0")
            fml(ws, f"{cc}{r}", "=" + "+".join(ref(COST74, f"{c}{r74}") for c in Q74[: qi + 1]), f"{cc}{first}", "0.0")
            fml(ws, f"{rev}{r}", f"={qc}{r}*{price}/1000", f"{rev}{first}", "0.0")
            fml(ws, f"{prf}{r}", f"={rev}{r}-{cc}{r}", f"{prf}{first}", "0.0")
    for c in cols:
        fml(ws, f"{c}{total}", f"=SUM({c}{first}:{c}{last})", f"{c}{total}", "0.0")


def _account26(ws, row_memo: int, row_total: int, fx_obj, label_tpl: str, value_tpl: str, cols=("F", "J", "N", "R", "V")):
    """Account 26 (memo, a part of the cost of sales) and the total line equal to the product lines."""
    _label(ws, f"B{row_memo}", "в т. ч. расходы по организации и управлению (счёт 26) — справочно, входят в себестоимость", label_tpl)
    fml(ws, f"F{row_memo}", f"={fx(fx_obj, 'acc26')}", value_tpl, "0.0")
    for c, src in zip("JNRV", ("C", "I", "Q", "P")):
        fml(ws, f"{c}{row_memo}", f"={ref(PLAN77, f'{src}45')}", value_tpl, "0.0")
    _label(ws, f"B{row_total}", "Итого (строка 29)", label_tpl)


def _merged_label(ws, rng: str, text: str, template: str) -> None:
    first = rng.split(":")[0]
    ws.merge_cells(rng)
    ws[first]._style = ws[template]._style
    _label(ws, first, text, template)


# ----------------------------------------------------------------------------------------------
MAP_11 = {8: (8, 8), 10: (10, 10), 15: (13, 13), 17: (15, 15), 28: (16, 16)}  # row of table 11 -> rows of 7.5 / 7.4
# 2026 estimate of the branch draft by crop: (quantity t, cost, revenue) — typed values of the project file are kept as they are
EST_2026 = {8: (592.8, "=ROUND(E8*408.34/1000,2)", 279.8), 12: (10.6, 3.1, 4.8), 14: (10.8, 7.9, 8.9), 15: (30, 7.8, 45.0), 17: (848.3, 993.7, 1089.6)}


def build_11(wb, fx_obj):
    ws = wb[T11]
    ws["B3"] = "ПРОГРАММА РЕАЛИЗАЦИИ ПРОДУКЦИИ РАСТЕНИЕВОДСТВА на 2027 год"
    ws["C18"], ws["C26"] = "Масло соевое", "Прочая продукция растениеводства"
    clear_block(ws, 8, "E", 32, "AF")
    clear_block(ws, 33, "F", 60, "AF")
    _programme(ws, MAP_11, 8, 28, 29)
    for r, (qty, cost, rev) in EST_2026.items():
        put(ws, f"E{r}", qty, "E8", "0.0")
        (fml if isinstance(cost, str) else put)(ws, f"F{r}", cost, "F8", "0.0")
        put(ws, f"G{r}", rev, "G8", "0.0")
        fml(ws, f"H{r}", f"=G{r}-F{r}", "H8", "0.0")
    # the crop totals of К_ФАКТ 2026 are the balancing item of the presentation: the part not allocated to crops is shown separately
    put(ws, "E28", "х", "E8")
    ws["C28"] = "Прочее (не распределено по культурам, до итогов оценки 2026)"
    fml(ws, "F28", f"={fxp(fx_obj, 'crops', 'G')}-SUM(F8:F27)", "F8", "0.0")
    fml(ws, "G28", f"={fxp(fx_obj, 'crops', 'F')}-SUM(G8:G27)", "G8", "0.0")
    fml(ws, "H28", "=G28-F28", "H8", "0.0")
    for c in "EFGH":
        fml(ws, f"{c}29", f"=SUM({c}8:{c}28)", f"{c}29", "0.0")
    ws.row_dimensions[30].hidden = False
    for c, plan in (("E", "I"), ("F", "J"), ("G", "K")):
        fml(ws, f"{c}30", f'=IF({c}29=0,"х",ROUND({plan}29/{c}29*100,1))', "E30", "0.0")
    fml(ws, "H30", '=IF(OR(F29<=0,H29<=0),"х",ROUND(L29/H29*100,1))', "E30", "0.0")
    _account26(ws, 33, 34, fx_obj, "B33", "F33")
    for c in "FJNRV":
        fml(ws, f"{c}34", f"={c}29", "F33", "0.0")
    _merged_label(ws, "B35:E35", "Выручка от реализации с НДС — справочно", "B33")
    _merged_label(ws, "B36:E36", "в т. ч. налоги с выручки (НДС)", "B33")
    fml(ws, "G35", f"={fxp(fx_obj, 'crops', 'D')}", "F33", "0.0")
    fml(ws, "G36", f"={fxp(fx_obj, 'crops', 'E')}", "F33", "0.0")
    for c, src in zip("KOSW", ("U", "Y", "AC", "AG")):
        fml(ws, f"{c}35", f"={ref(REV75, f'{src}7')}", "F33", "0.0")
    for c, src in zip("KOSW", ("C", "I", "M", "Q")):
        fml(ws, f"{c}36", f"={ref(PLAN77, f'{src}42')}", "F33", "0.0")
    put(ws, "Z7", "Рентабельность продаж, % (справочно)", "X7")
    _wrap(ws, "Z7")
    for r in range(8, 30):
        fml(ws, f"Z{r}", f'=IF(K{r}=0,"х",ROUND(L{r}/K{r}*100,1))', "X8", "0.0")
    ws.column_dimensions["Z"].width = 11
    sign_block(ws, 38, roles=("director", "economist", "agronomist"), label_col="C", line_col="G")
    ws.print_area = f"{q(T11)}!$B$2:$Z$43"
    return ws


# ----------------------------------------------------------------------------------------------
MAP_23 = {8: (20, 19), 10: (19, 18)}  # meat, milk


def build_23(wb, fx_obj):
    ws = wb[T23]
    ws["B2"] = "ПРОГРАММА РЕАЛИЗАЦИИ ПРОДУКЦИИ ЖИВОТНОВОДСТВА на 2027 год, тыс. руб."
    clear_block(ws, 7, "E", 16, "AF")
    clear_block(ws, 18, "A", 40, "AF")
    _programme(ws, MAP_23, 7, 12, 13)
    # 2026 estimate: physical weight and the cost / revenue / profit of К_ФАКТ 2026
    for r, prod, qty in ((8, "meat", fxp(fx_obj, "meat", "B")), (10, "milk", ref(S21, "D10"))):
        fml(ws, f"E{r}", f"={qty}", "E8", "0.0")
        for c, src in zip("FGH", "GFH"):
            fml(ws, f"{c}{r}", f"={fxp(fx_obj, prod, src)}", "F8", "0.0")
    for c in "EFGH":
        fml(ws, f"{c}13", f"={c}8+{c}10", "F13", "0.0")
    _account26(ws, 14, 15, fx_obj, "B14", "F13")
    for c in "FGHJKLMNOPQRSTUVWX":
        fml(ws, f"{c}15", f"={c}13", "F13", "0.0")
    ws["B15"] = "Итого (строка 13)"
    _merged_label(ws, "B16:C16", "Выручка от реализации с НДС — справочно", "B14")
    fml(ws, "G16", f"={fxp(fx_obj, 'milk', 'D')}+{fxp(fx_obj, 'meat', 'D')}", "F13", "0.0")
    for c, src in zip("KOSW", ("U", "Y", "AC", "AG")):
        fml(ws, f"{c}16", f"={ref(REV75, f'{src}17')}", "F13", "0.0")
    ws["C17"], ws["H17"] = "Директор филиала", "А.В. Дюрдь"
    ws["C17"].font = ws["H17"].font = Font(name="Times New Roman", size=11)
    sign_block(ws, 18, roles=("economist", "zootechnician"), label_col="C", line_col="H")
    ws.print_area = f"{q(T23)}!$B$1:$X$22"
    return ws


# ----------------------------------------------------------------------------------------------
# comparable prices of the gross output sheet (row of table 13 -> row of ВП2026)
VP_PRICE = {11: 15, 12: 14, 13: 16, 14: 17, 19: 18, 21: 20, 22: 19, 24: 30, 29: 23, 30: 24, 33: 26, 36: 33, 39: 33, 50: 25, 51: 28,
            52: 27, 53: 26}
COST_ROWS = (11, 12, 13, 14, 19, 21, 22, 24, 25, 26, 28, 29, 33, 34)  # rows with a cost calculation of their own
GRAIN_ROWS = (11, 12, 13, 14, 19)  # x 0.93 as in the draft (share of grain in the initial weight)
K_SUMS = {9: (10, 15), 10: (11, 12, 13, 14), 15: (16, 17, 18, 19, 20), 23: (24, 25), 27: (28, 30, 33, 34), 35: (36, 41),
          36: (37, 38, 39, 40), 43: (9, 21, 22, 23, 26, 27, 35, 34), 44: (45, 46), 55: (43, 44, 54)}


def build_13(wb):
    """ПРОИЗВОДСТВО И СБСТ РАСТЕН. 13: technological cost of the draft (relinked), completed material costs, guards and a check against 7.4."""
    ws = wb[T13C]
    num, dec = "#,##0", "0.0"
    t13 = q(T13C)
    ws["C4"] = "ПРОИЗВОДСТВО И СЕБЕСТОИМОСТЬ ПРОДУКЦИИ РАСТЕНИЕВОДСТВА на 2027 год"
    # spring grain legumes (lupine) and catch crops: areas and output of the approved production plan
    ws["C19"] = "         зернобобовые (люпин)"
    for addr, src, tpl in (("D19", "H18", "D13"), ("G19", "J18", "G13"), ("H19", "N18", "H13"), ("D54", "H68", "D53"),
                           ("G54", "J68", "G53"), ("H54", "J68", "H53"), ("H39", "N44", "H39")):
        fml(ws, addr, f"={ref(R4, src)}", tpl, num)
    ws["H54"] = "=G54"
    for addr, col in (("E", "G"), ("F", "H")):
        fml(ws, f"{addr}19", f'=IF(D19=0,0,ROUND({col}19/D19*10,2))', f"{addr}13", "0.00")
    ws["I19"] = "=ROUND(H19*AF19/1000,1)"
    ws["P19"] = "=ROUND($AI$8*D19*0.8,1)"
    ws["Q19"] = "=ROUND(P19*0.3,1)"
    ws["R19"] = f"=ROUND({ref(VSP, 'G19')}/1000,1)"
    ws["S19"] = f"=ROUND({ref(UD, 'V19')}/1.2,2)"
    ws["T19"] = f"=ROUND({ref(VSP, 'T19')}/1000,1)"
    ws["V19"] = "=ROUND($AF$8*D19,1)"
    ws["X19"] = "=ROUND(15/(D$9+D$21+D$22+D$23)*D19,1)"
    # allocation of the lump sum of spare parts over the areas (the denominator is the one of rows 11-14 of the draft)
    ws["Y19"] = (f"=ROUND(415/(D$10/2+D$15+D$21+D$22+D$23/2+D$28/3+D$31/2+D$32+D$33+D$41+D$35/4+D$45"
                 f"+{ref(NZP, 'C19')}/2+{ref(NZP, 'C12')}/2+{ref(NZP, 'C15')}/4)*D19/2,1)")
    for addr in ("I19", "P19", "Q19", "R19", "T19", "V19", "X19", "Y19", "U19", "Z19", "AC19", "AD19"):
        ws[addr].number_format = dec
    ws["S19"].number_format = "0.00"
    ws["U19"] = "=V19+Z19"
    ws["Z19"] = "=SUM(W19:Y19)"
    ws["AC19"] = f"={ref(VSP, 'AS19')}"
    ws["AD19"] = f"={ref(VSP, 'AV19')}/1000"
    ws["AE19"] = 0
    # technology cards of the branch: seeds, plant protection products and labour of the crops with typed leftovers
    for r, vr in ((11, 10), (13, 12), (14, 13)):
        ws[f"T{r}"] = f"=ROUND({ref(VSP, f'T{vr}')}/1000,1)"
    ws["T24"] = f"=ROUND({ref(VSP, 'T24')}/1000,1)"
    ws["P11"] = "=ROUND($AI$8*D11*0.8,1)"
    ws["R31"] = f"=ROUND({ref(VSP, 'G31')}/1000,1)"
    ws["AD24"] = f"={ref(VSP, 'AV24')}/1000"
    ws["AJ8"] = 0.7393  # other costs to payroll: the cached value of the lost AH5 formula of the draft
    # material costs = seeds + fertilizers + plant protection + other + fuel;
    # total = material + labour + social insurance + maintenance of fixed assets + work in progress
    for r in range(9, 56):
        ws[f"K{r}"] = "=" + "+".join(f"{c}{r}" for c in ("R", "S", "T", "AA", "AD"))
    for r, parts in K_SUMS.items():
        ws[f"K{r}"] = "=" + "+".join(f"K{x}" for x in parts)
    ws["K51"], ws["K52"], ws["K53"] = "=K30-K31", "=K29+K47", "=K33"
    for r in COST_ROWS:
        ws[f"J{r}"] = f"=(K{r}+P{r}+Q{r}+U{r}+AE{r})" + ("*0.93" if r in GRAIN_ROWS else "")
    ws["J27"] = "=K27+P27+Q27+U27+AE27"  # the draft took the depreciation V27 instead of the maintenance of fixed assets U27
    for r in [x for x in range(9, 44) if x != 10] + [50, 52, 53, 54]:  # rows with an output of their own (row 10 is a subtotal of areas)
        ws[f"E{r}"] = f'=IF(D{r}=0,0,ROUND(G{r}/D{r}*10,2))'
        ws[f"F{r}"] = f'=IF(D{r}=0,0,ROUND(H{r}/D{r}*10,2))'
    for r in sorted(set(COST_ROWS) | set(K_SUMS) | {51, 52, 53}):
        ws[f"L{r}"] = f'=IF(G{r}=0,0,ROUND(J{r}/G{r}*1000,2))'
        ws[f"M{r}"] = f'=IF(H{r}=0,0,J{r}/H{r}*1000)'
        ws[f"N{r}"] = f'=IF(H{r}=0,0,ROUND(K{r}/H{r}*1000,2))'
    # work in progress at the beginning of the year: one source — the estimate of the branch (column S of НЗП 16); at the end — НЗП 16
    for r, src in ((11, "S7"), (12, "S8"), (13, "S9"), (14, "S10"), (24, "S12")):
        ws[f"AE{r}"] = f"={ref(NZP, src)}"  # winter crops sown in the autumn of 2026
        ws[f"AE{r}"].number_format = dec
    for addr, src in (("AG11", "D7"), ("AG13", "D9"), ("AG14", "D10"), ("AG24", "D13")):
        ws[addr] = f"={ref(NZP, src)}"
        ws[addr].number_format = dec
    # comparable prices: the single source is the gross output sheet
    for r, vr in VP_PRICE.items():
        ws[f"AF{r}"] = f"={ref(VP, f'B{vr}')}"
        ws[f"AF{r}"].number_format = "0.00"
    clear_block(ws, 9, "AI", 10, "AR")  # typed 2026 helper block
    clear_block(ws, 42, "AI", 42, "AJ")
    # reconciliation of the bottom-up costs with the top-down material costs (rows 62-64 of the draft)
    ws["J62"] = None
    ws["K62"] = f"={ref(MTZ12, 'J22')}-R62-S62-T62-AD62"
    ws["R62"] = f"={ref(MTZ12, 'J10')}"
    # unit costs per crop (helper rows): guards against zero areas
    for addr, num_, den_ in (("J68", "J12", "G12"), ("J70", "J15", "G15"), ("J71", "J16", "G16"), ("J72", "J17", "G17"), ("J74", "J18", "G18"),
                             ("J75", "J19", "H19"), ("J76", "J20", "G20"), ("J80", "J26", "H26")):
        ws[addr] = f"=IF({den_}=0,0,{num_}/{den_})"
    ws["J73"] = 0
    _label(ws, "C58", "Ведущий экономист", "C57")
    ws["G58"] = "А.С. Подберезский"
    ws["G58"].font = Font(name="Times New Roman", size=11)
    # check block: unit cost of the sold production (calculator 7.4) against the technological cost of table 13
    _label(ws, "C83", "Сверка себестоимости единицы реализованной продукции с калькулятором (табл. 7.4)", "C57", bold=True)
    for col, text in zip("CDEFGHIJ", ("Культура", "Реализация, т (7.5)", "Себестоимость 1 т по 7.4, руб.", "Себестоимость 1 т по табл. 13, руб.",
                                       "Отклонение, %", "Себестоимость по 7.4, тыс. руб.", "По табл. 13 на объём реализации, тыс. руб.",
                                       "Отклонение, тыс. руб.")):
        put(ws, f"{col}84", text)
        style_header(ws, f"{col}84")
        _wrap(ws, f"{col}84")
    ws.row_dimensions[84].height = 58
    for r, name, r75, r13 in ((85, "Пшеница", 8, 11), (86, "Тритикале", 10, 13), (87, "Соя", 13, 22), (88, "Рапс", 15, 24)):
        put(ws, f"C{r}", name)
        fml(ws, f"D{r}", f"={ref(REV75, f'G{r75}')}", "D85", "0.0")
        fml(ws, f"E{r}", f"={ref(COST74, f'H{r75}')}", "E85", "0.00")
        fml(ws, f"F{r}", f"=M{r13}", "F85", "0.00")
        fml(ws, f"G{r}", f'=IF(E{r}=0,"х",ROUND((F{r}/E{r}-1)*100,1))', "G85", "0.0")
        fml(ws, f"H{r}", f"=D{r}*E{r}/1000", "H85", "0.0")
        fml(ws, f"I{r}", f"=D{r}*F{r}/1000", "I85", "0.0")
        fml(ws, f"J{r}", f"=I{r}-H{r}", "J85", "0.0")
    put(ws, "C89", "Итого")
    for col in "HIJ":
        fml(ws, f"{col}89", f"=SUM({col}85:{col}88)", "H85", "0.0")
        style_cell(ws, f"{col}89", "0.0", bold=True)
    _label(ws, "C91", "Калькулятор (7.4) относит затраты филиала на реализованную продукцию по ценам и себестоимости калькулятора; "
                      "табл. 13 — технологические затраты по культурам. Расхождения показаны в пояснительной записке.", None, italic=True, size=9)
    for col in "DEFGHIJ":
        if not ws.column_dimensions[col].width or ws.column_dimensions[col].width < 11:
            ws.column_dimensions[col].width = 11
    ws.print_area = f"{t13}!$B$3:$AD$58"
    return ws


# ----------------------------------------------------------------------------------------------
def build_vsp(wb):
    """ВСПОМОГАТЕЛЬНОЕ РАСТЕНИЕВОДСТВО: material costs by technology; zero-area crops must not divide by zero."""
    ws = wb[VSP]
    ws.sheet_state = "visible"
    ws["A1"] = "ВСПОМОГАТЕЛЬНЫЙ РАСЧЁТ МАТЕРИАЛЬНЫХ ЗАТРАТ РАСТЕНИЕВОДСТВА ПО ТЕХНОЛОГИЯМ на 2027 год"
    ws["A1"].font = Font(name="Times New Roman", size=12, bold=True)
    ws["A2"] = ("Источники: площади и урожайность — РАСТЕНИЕВОДСТВО 4 (утверждённая производственная часть); нормы расхода и цены "
                "семян, средств защиты растений и ГСМ — технологические карты филиала (проект файла).")
    ws["A2"].font = Font(name="Times New Roman", size=9, italic=True)
    for addr, f in (("D19", f"={ref(R4, 'J18')}"), ("D13", f"={ref(R4, 'J11')}"), ("D35", "=D36+D41"), ("D8", "=D9+SUM(D15:D20)"), ("D9", "=SUM(D10:D13)"),
                    ("D27", "=D28+D30+D31+D32+D33+D34"), ("D55", "=D8+D21+D22+D23+D27+D35+D50+D51+D52+D53+D54")):
        ws[addr] = f
        ws[addr].number_format = "#,##0"
    for r in range(8, 57):
        for col in ("AS", "AV"):
            c = ws[f"{col}{r}"]
            if isinstance(c.value, str) and c.value.startswith("=") and f"/B{r}" in c.value:
                c.value = f'=IF(B{r}=0,0,{c.value[1:]})'
    ws.print_area = f"{q(VSP)}!$A$1:$T$55"
    return ws


# ----------------------------------------------------------------------------------------------
def build_nzp(wb):
    """НЕЗАВЕРШЕННОЕ ПРОИЗВОДСТВО 16: winter sowing for the 2028 crop, winter rapeseed and autumn ploughing."""
    ws = wb[NZP]
    ws.sheet_state = "visible"
    ws["B2"] = "НЕЗАВЕРШЕННОЕ ПРОИЗВОДСТВО И СЕБЕСТОИМОСТЬ ПРОДУКЦИИ РАСТЕНИЕВОДСТВА на 2027 год"
    ws["R6"] = "=IF(C6=0,0,ROUND(D6/C6*1000,0))"
    ws["E10"] = f"={ref(UD, 'V47')}/1.2"  # barley of the 2028 sowing block
    ws["H10"] = "=ROUND(Y10*C10/1000,1)"
    ws["H10"].number_format = "0.0"
    ws.merge_cells("S4:S5")
    put(ws, "S4", "Незавершённое производство на начало 2027 г. (под урожай 2027), тыс. руб.", "R4")
    _wrap(ws, "S4")
    ws.column_dimensions["S"].width = 14
    # totals of the crop industry including work in progress (costs of table 13 + WIP of the year)
    ws["B23"] = "Всего затрат по растениеводству с учётом незавершённого производства:"
    for col, src in (("D", "J55"), ("E", "S55"), ("F", "T55"), ("G", "R55"), ("H", "AD55"), ("I", "P55"), ("J", "Q55"), ("K", "U55"),
                     ("L", "V55"), ("Q", "AA55")):
        ws[f"{col}23"] = f"={ref(T13C, src)}+{col}22"
        ws[f"{col}23"].number_format = "0.0"
    ws["D27"] = "А.С. Подберезский"
    ws.print_area = f"{q(NZP)}!$B$1:$S$27"
    return ws


def fix_vp_nzp(wb):
    """ВП2026: change of the work in progress = closing area (НЗП 16) less the area sown in the previous autumn."""
    ws = wb[VP]
    ws["J36"] = f"={ref(NZP, 'C6')}-{ref(R4, 'H7')}"
    ws["J37"] = f"={ref(NZP, 'C12')}-{ref(R4, 'H23')}"
    ws["J38"] = f"={ref(NZP, 'C15')}-H38"
    # spring barley and grain legumes (lupine) of the approved production plan were missing in the draft
    ws["H18"], ws["J17"], ws["J18"] = f"={ref(R4, 'G18')}", f"={ref(R4, 'N11')}", f"={ref(R4, 'N18')}"


# ----------------------------------------------------------------------------------------------
# balance row -> production cells of РАСТЕНИЮВОДСТВО 4, row of table 11 (sales), row of 8.2 (seeds), unit cost cell of table 13,
# closing stock of 2026 (typed in the source draft), price before the new harvest (rub/t, source draft), share of the feed use before the harvest
BAL_ROWS = {
    8: dict(prod=("N10", "N13"), sale=8, seeds=13, cost="M11", stock=520, price=350, kind="stock"),
    9: dict(prod=("N8",), cost="M12", stock=0, price=350),
    10: dict(prod=("N9", "N16"), sale=10, seeds=12, feed="triticale", cost="M13", stock=63, price=400, share=0.439, kind="feed"),
    11: dict(prod=("N11", "N14"), sale=12, seeds=14, cost="M14", stock=0, price=350, kind="stock"),
    13: dict(prod=("N15",), cost="M18", price=350),
    14: dict(prod=("N21",), sale=15, seeds=6, cost="M22", stock=200, kind="stock"),
    15: dict(prod=("N19",), sale=14, seeds=7, feed="corn", cost="M21", stock=300, price=260, share=0.859, kind="feed"),
    19: dict(prod=("N18",), seeds=8, feed="rest", cost="M19", price=400, share=0.439, kind="feed"),
    20: dict(prod=("N22",), sale=17, seeds=15, cost="M24", stock=0, kind="stock"),
    24: dict(prod=("J64",), feed="D38", cost="hay", stock=252, price=100, share=0.407, kind="feed"),
    25: dict(prod=("J66",), feed="D39", cost="L52", stock=10720, price=75, share=0.414, kind="feed"),
    26: dict(prod=("J65",), feed="D40", cost="L51", price=110, kind="feed"),
    27: dict(prod=("J67",), feed="D42", cost="L53", stock=15066, price=50, share=0.667, kind="feed"),
    28: dict(straw=True, feed="D43", cost="L60", price=40, kind="feed"),
    29: dict(prod=("N41",), seeds=(9, 10), kind="seeds"),
}
FEED_EXPR = {"triticale": f"{ref(FEED, 'D5')}*{ref(FEED, 'L6')}+{ref(FEED, 'D21')}*{ref(FEED, 'L22')}",  # grain part of the recipes
             "corn": f"{ref(FEED, 'D5')}*{ref(FEED, 'L5')}+{ref(FEED, 'D21')}*{ref(FEED, 'L21')}"}


def build_17(wb):
    """БАЛАНС ПРОДУКЦИИ РАСТЕНИЕВОДСТВА: closes with table 11 (sales), the feed requirement and the seed sheets."""
    ws = wb[BAL]
    ws.sheet_state = "visible"
    ws["B2"] = "БАЛАНС ПРОДУКЦИИ РАСТЕНИЕВОДСТВА на 2027 год, тонн"
    clear_block(ws, 7, "C", 32, "AC")
    for rng in ("V4:V6", "X4:X6", "Y4:Y6", "AB4:AB6", "AC4:AC6"):
        ws.merge_cells(rng)
    _label(ws, "X3", "Израсходовано на корма:", None, italic=True, size=9)
    for addr, text in (("V4", "Доля расхода на корма до урожая 2027 г."), ("X4", "Цена до урожая (запас на начало года), руб./т"),
                       ("Y4", "Себестоимость 1 т урожая 2027 г. (табл. 13), руб./т"), ("Z4", "тыс. руб.: до урожая"),
                       ("AA4", "от урожая"), ("AB4", "всего, тыс. руб."), ("AC4", "Средняя себестоимость 1 т, руб.")):
        put(ws, addr, text, "C4")
        _wrap(ws, addr)
    for r, h in ((4, 46), (5, 30)):
        ws.row_dimensions[r].height = max(ws.row_dimensions[r].height or 0, h)
    for r, d in BAL_ROWS.items():
        put(ws, f"C{r}", d.get("stock", 0), "C8", "0.0")
        if d.get("straw"):
            ws[f"D{r}"] = f"=ROUND({ref(R4, 'N6')}*0.7,0)"  # straw: 70 % of the grain weight (as in the draft)
        else:
            ws[f"D{r}"] = "=" + "+".join(ref(R4, c) for c in d["prod"])
        ws[f"D{r}"].number_format = "0.0"
        for c in "FGHLMNO":
            put(ws, f"{c}{r}", 0, f"{c}8", "0.0")
        if d.get("sale"):
            ws[f"F{r}"] = f"={ref(T11, f'I{d['sale']}')}"
        if d.get("feed") == "rest":  # the remainder goes to feed
            ws[f"I{r}"] = f"=MAX(0,C{r}+D{r}+E{r}-F{r}-L{r})"
        elif d.get("feed") in FEED_EXPR:
            ws[f"I{r}"] = f"={FEED_EXPR[d['feed']]}"
        elif d.get("feed"):
            ws[f"I{r}"] = f"={ref(FEED, d['feed'])}"
        else:
            put(ws, f"I{r}", 0, "I8", "0.0")
        ws[f"I{r}"].number_format = "0.0"
        if d.get("share"):
            put(ws, f"V{r}", d["share"], "C8", "0.000")
            ws[f"J{r}"] = f"=ROUND(I{r}*V{r},0)"
        else:
            put(ws, f"J{r}", 0, "J8", "0.0")
        ws[f"K{r}"] = f"=I{r}-J{r}"
        for c in "JK":
            ws[f"{c}{r}"].number_format = "0.0"
        if d.get("seeds") and isinstance(d["seeds"], int):
            ws[f"L{r}"], ws[f"E{r}"] = f"={ref(S82, f'D{d['seeds']}')}", f"={ref(S82, f'I{d['seeds']}')}"
        elif d.get("seeds"):
            ws[f"L{r}"] = "=" + "+".join(ref(S82, f"D{x}") for x in d["seeds"])
            ws[f"E{r}"] = "=" + "+".join(ref(S82, f"I{x}") for x in d["seeds"])
        elif d.get("feed") == "D38":  # hay: the deficit to the requirement is purchased
            ws[f"E{r}"] = f"=MAX(0,I{r}+L{r}+M{r}+N{r}-C{r}-D{r})"
        else:
            put(ws, f"E{r}", 0, "E8", "0.0")
        for c in "EL":
            ws[f"{c}{r}"].number_format = "0.0"
        ws[f"P{r}"] = f"=C{r}+D{r}+E{r}-F{r}-H{r}-I{r}-L{r}-M{r}-N{r}"
        put(ws, f"S{r}", 0, "S8", "0.0")
        kind = d.get("kind")
        if kind == "seeds":
            ws[f"Q{r}"] = f"=P{r}"
        else:
            put(ws, f"Q{r}", 0, "Q8", "0.0")
        ws[f"R{r}"] = f"=P{r}-Q{r}-S{r}" if kind == "feed" else 0
        ws[f"T{r}"] = f"=P{r}-Q{r}-S{r}-R{r}" if kind != "feed" else 0
        for c in "PQRT":
            ws[f"{c}{r}"].number_format = "0.0"
        # valuation of the feed use: before the harvest at the cost of the opening stock, after it at the cost of the 2027 crop
        if d.get("price"):
            put(ws, f"X{r}", d["price"], "X8", "0.00")
            if d["cost"] == "hay":  # no cost card for the hayfields in table 13: comparable price as a proxy
                ws[f"Y{r}"] = f"={ref(VP, 'B25')}"
            else:
                ws[f"Y{r}"] = f"={ref(T13C, d['cost'])}"
            ws[f"Y{r}"].number_format = "0.00"
            ws[f"Z{r}"], ws[f"AA{r}"], ws[f"AB{r}"] = f"=ROUND(J{r}*X{r}/1000,1)", f"=ROUND(K{r}*Y{r}/1000,1)", f"=Z{r}+AA{r}"
            ws[f"AC{r}"] = f'=IF(I{r}=0,0,ROUND(AB{r}*1000/I{r},0))'
            for c in "ZAAB":
                ws[f"{c}{r}"].number_format = "0.0" if c != "AC" else "0"
    for c in "CDEFGHIJKLMNOPQRST":
        ws[f"{c}7"] = f"=SUM({c}8:{c}17)"
        ws[f"{c}18"] = f"={c}19"
        for r in (7, 18):
            ws[f"{c}{r}"].number_format = "0.0" if c != "E" else "0.0"
    _label(ws, "B30", "Итого израсходовано на корма, тыс. руб.", "B29")
    for col in "ZAAB":
        fml(ws, f"{col}30", f"=SUM({col}8:{col}29)", f"{col}8", "0.0")
        style_cell(ws, f"{col}30", "0.0", bold=True)
    ws["F33"] = "А.С. Подберезский"
    _label(ws, "B35", "Контроль: наличие на конец года не отрицательно", "B31")
    fml(ws, "F35", '=IF(MIN(P7:P29)>=0,"OK","ДЕФИЦИТ")', "F31")
    _label(ws, "B36", "Контроль: реализация совпадает с таблицей 11 (объём, т)", "B31")
    fml(ws, "F36", f'=IF(ABS(SUM(F8:F29)-{ref(T11, "I29")})<0.01,"OK","расхождение")', "F31")
    for col in ("V", "X", "Y", "Z", "AA", "AB", "AC"):
        ws.column_dimensions[col].width = 10
    ws.print_area = f"{q(BAL)}!$B$1:$T$36"
    return ws


# ----------------------------------------------------------------------------------------------
def build_feed(wb):
    """РАСЧЕТ ПОТРЕБНОСТИ В КОРМАХ: grain of the compound feed at the cost of table 13."""
    ws = wb[FEED]
    ws["A1"] = "Расчет потребности в кормах для производства продукции животноводства на 2027 год"
    ws["M5"] = f"={ref(T13C, 'M21')}"  # maize grain
    ws["M6"] = f"={ref(T13C, 'M13')}"  # triticale: the grain part of both recipes
    ws["F6"] = f"={ref(VP, 'B25')}"  # hay: no cost card for the hayfields in table 13, comparable price as a proxy
    ws["D19"] = f"={ref(P18, 'Z300')}/10"  # total weight gain, the same source as form 6.8
    clear_block(ws, 4, "R", 9, "U")  # scratch calculations of the draft
    ws["Z20"] = None
    ws["R12"] = None
    _label(ws, "K14", "Зерно урожая 2027 г. — по себестоимости таблицы 13", None, italic=True, size=9)
    _label(ws, "A49", "Главный зоотехник", "A48")
    ws["D49"] = "И.И. Мазуркевич"
    ws["D49"].font = Font(name="Times New Roman", size=11)
    _label(ws, "A50", "Ведущий экономист", "A48")
    ws["D50"] = "А.С. Подберезский"
    ws["D50"].font = Font(name="Times New Roman", size=11)
    return ws


def build_recipe(wb):
    """рецепт комбикорма: cost of the recipes by animal group with the 2027 grain prices of table 13."""
    ws = wb[RECIPE]
    ws.sheet_state = "visible"
    blocks = (("B", "D", "F"), ("H", "J", "L"), ("N", "P", "R"), ("T", "V", "X"), ("Z", "AB", "AD"), ("AF", "AH", "AJ"))  # price, cost, share
    for r in (2, 22):
        for c in ws[r]:
            if isinstance(c.value, str) and "2019" in c.value:
                c.value = c.value.replace("2019", "2027")
    # before the new harvest the grain comes from the opening stock (balance 17), after it from the 2027 crop (table 13)
    opening = {6: "X15", 7: "X10", 8: "X8", 9: "X11"}
    for price, cost, share in blocks:
        for r, cell in opening.items():
            ws[f"{price}{r}"] = f"={ref(BAL, cell)}"
            ws[f"{price}{r}"].number_format = "0.00"
        for r in range(26, 38):  # specific weight of a cost: share in the total of the same block (row 38)
            c = ws[f"{share}{r}"]
            if isinstance(c.value, str) and c.value.startswith("="):
                c.value = c.value.replace(f"{cost}$18", f"{cost}$38")
    ws["B29"] = f"={ref(T13C, 'M14')}"  # barley: the draft referred to the row of spring wheat
    for cell in ("N15", "N35", "AF16", "AF36"):  # soya bean of the recipes
        ws[cell] = f"={ref(T13C, 'M22')}"
        ws[cell].number_format = "0.00"
    for cell in ("B3", "B23"):  # requirement of the groups: КДР-60 — dairy herd, КНР-61 — young and fattening cattle
        ws[cell] = f"={ref(FEED, 'D5')}"
    for cell in ("H3", "H23"):
        ws[cell] = f"={ref(FEED, 'D21')}"
    _label(ws, "A40", "Зерно урожая 2027 г. — по себестоимости таблицы 13; до урожая — по себестоимости запасов на начало года (таблица 17); "
                      "покупные компоненты — цены закупки проекта файла. Потребность в комбикорме на 2027 г. проставлена для КДР-60 и КНР-61 "
                      "по расчёту потребности в кормах (дойное стадо / молодняк и скот на откорме) — уточняется главным зоотехником.", None,
          italic=True, size=9)
    return ws


# ----------------------------------------------------------------------------------------------
def build_mtz12(wb, a):
    """РАСЧЕТ МТЗ + ДОРАБОТКА 12: material costs of the crop industry (helper of the reconciliation in table 13)."""
    ws = wb[MTZ12]
    ws.sheet_state = "visible"
    ws["B2"] = "РАСЧЕТ МАТЕРИАЛЬНЫХ ЗАТРАТ С УЧЕТОМ ДОРАБОТКИ ПРОДУКЦИИ РАСТЕНИЕВОДСТВА на 2027 год"
    ws["E4"], ws["H4"] = "2025г. (оценка)", "2027г. (план)"  # E-I keep the typed values of the draft (no 2026 estimate by elements)
    clear_block(ws, 7, "J", 24, "T")
    t13, nzp = q(T13C), q(NZP)
    fml(ws, "J8", f"={t13}!S55+{nzp}!E22", "J8", "0.0")
    fml(ws, "J9", f"={t13}!T55+{nzp}!F22", "J8", "0.0")
    fml(ws, "J10", f"={nzp}!G22+{t13}!R55-{t13}!R10", "J8", "0.0")
    for addr, val in (("J12", 0), ("J17", 0), ("J18", 26), ("J19", 35), ("J20", 610.5), ("J21", 0)):
        put(ws, addr, val, "J8", "0.0")
    fml(ws, "J13", "=H13*I13", "J8", "0.0")
    for addr, f in (("J15", "=J16+J17+J18+J19"), ("J16", f"={t13}!AD55-J18-J19"), ("J22", "=J8+J9+J10+J13+J15+J20+J21"),
                    ("J23", "=J24-J22"), ("J24", "=J8*1.2+J9*1.2+J13*1.2+J10*1.1+J15*1.2+J20*1.2")):
        fml(ws, addr, f, "J8", "0.0")
    for r in (8, 9, 10, 13, 15, 18, 19, 20, 22, 24):
        fml(ws, f"K{r}", f'=IF(G{r}=0,"х",ROUND(J{r}/G{r}*100,1))', "K8", "0.0")
    # cumulative quarters: seasonality of the costs (К_ДОПУЩЕНИЯ 2027, section 10)
    season = {8: "mat_q", 9: "mat_q", 10: "mat_q", 12: "mat_q", 15: "fuel_q", 16: "fuel_q", 17: "fuel_q", 18: "fuel_q", 19: "fuel_q",
              20: "works_q", 21: "mat_q"}
    for qi, (vc, pc, qc) in enumerate((("N", "L", "M"), ("Q", "O", "P"), ("T", "R", "S"))):
        for r, key in season.items():
            put(ws, f"{pc}{r}", "х", "L8")
            put(ws, f"{qc}{r}", "х", "M8")
            fml(ws, f"{vc}{r}", f"=ROUND(J{r}*{a.q(key, qi)},1)", "N8", "0.0")
        fml(ws, f"{pc}13", "=H13", "L8", "0.00")
        fml(ws, f"{qc}13", f"=ROUND(I13*{a.q('el_q', qi)},1)", "M8", "0.0")
        fml(ws, f"{vc}13", f"=ROUND({qc}13*{pc}13,1)", "N8", "0.0")
        for r in (15, 22, 23, 24):
            put(ws, f"{pc}{r}", "х", "L8")
            put(ws, f"{qc}{r}", "х", "M8")
        fml(ws, f"{vc}15", f"=SUM({vc}16:{vc}19)", "N8", "0.0")
        fml(ws, f"{vc}22", f"={vc}8+{vc}9+{vc}10+{vc}13+{vc}15+{vc}20+{vc}21", "N8", "0.0")
        fml(ws, f"{vc}24", f"={vc}8*1.2+{vc}9*1.2+{vc}13*1.2+{vc}10*1.1+{vc}15*1.2+{vc}20*1.2", "N8", "0.0")
        fml(ws, f"{vc}23", f"={vc}24-{vc}22", "N8", "0.0")
    _label(ws, "B26", "Оценка 2026 г. по элементам материальных затрат растениеводства филиалом не представлена; графы E-G содержат данные 2025 г.",
           None, italic=True, size=9)
    _label(ws, "B27", "Ведущий экономист", "B21")
    ws["J27"] = "А.С. Подберезский"
    ws["J27"].font = Font(name="Times New Roman", size=11)
    return ws


def build_mtz24(wb):
    """РАСЧЕТ МТЗ (животноводство): labels, guards and scratch; the feed cost is linked in the livestock stage."""
    ws = wb[MTZ24]
    ws.sheet_state = "visible"
    ws["E4"], ws["H4"] = "2025г. (оценка)", "2027г. (план)"
    for addr, guard in (("E8", "F8"), ("F12", "E12")):  # price per unit of the 2025 block
        c = ws[addr]
        if isinstance(c.value, str) and c.value.startswith("="):
            c.value = f"=IF({guard}=0,0,{c.value[1:]})"
    for r in range(8, 25):
        c = ws[f"K{r}"]
        if isinstance(c.value, str) and c.value.startswith("="):
            c.value = f'=IF(G{r}=0,"х",{c.value[1:]})'
    clear_block(ws, 7, "X", 14, "Z")
    ws["F25"] = "А.С. Подберезский"
    return ws
