"""Livestock production cost (7.3 / 25), live weight (26) and livestock material costs (МТЗ 24).

Unit costs of the calculator are binding: the milk cost is the annual milk cost of 7.4, the cost of the weight gain is
solved so that the average cost of the live weight of 26 equals the calculator (7.4!H19). The cost structure by elements
keeps the draft of the branch (feeds — from the feed requirement sheet) and is scaled to the calculator totals by one
coefficient per group shown in column R.
"""
from openpyxl.styles import Alignment, Font

from .common import INPUT_FILL, q, ref, sign_block, style_header
from .core import COST74, REV75, clear_block, fml, put
from .crops import BAL, FEED, MTZ24, _label, _merged_label, _wrap
from .sources import fx
from .summary import S68, VP

C25, W26, P18, M19 = "СЕБЕСТОИМОСТЬ ЖИВОТНОВОДСТВА 25", "ЖИВОЙ ВЕС 26", "ПРИВЕС 18", "МОЛОКО 19"
T28, T29 = "ТАБЛИЦА 28", "ТАБЛИЦА 29"
# ТАБЛИЦА 29: row of a feed -> (natural weight and feed units of its requirement in РАСЧЕТ ПОТРЕБНОСТИ В КОРМАХ, the row of
# БАЛАНС ПРОДУКЦИИ РАСТЕН. 17 with the opening stock, the harvest and the purchases of the feed; None — the draft's own cells)
T29_FEEDS = {7: ("D37", "C37", None), 10: ("D42", "C42", 27), 11: ("D40", "C40", 26), 14: ("D38", "C38", 24),
             15: ("D39", "C39", 25), 16: ("D43", "C43", 28), 19: ("D45", "C45", None)}
T29_GROUPS = {6: (7, 8), 9: (10, 11, 12), 13: (14, 15, 16)}  # «всего» lines -> their feeds
T28_ROWS = {6: ("milk_prod", "C16"), 7: ("gain", "C32")}  # ТАБЛИЦА 28: row -> (the output of 2026 in К_ФАКТ 2026, the requirement of 2027)
ELEMENTS = ("E", "F", "G", "H", "I", "J", "K", "L", "M", "N", "O")
ELEMENT_NAMES = ("оплата труда", "отчисления на соц. нужды", "корма", "работы и услуги сторонних организаций",
                 "содержание ОС и амортизация", "ГСМ", "энергоресурсы", "счёт 23, 25", "прочие", "в т. ч. ветпрепараты", "в т. ч. запчасти")


def build_26(wb):
    """ЖИВОЙ ВЕС 26: калькуляция себестоимости живой массы скота (молодняк всех возрастов и откорм взрослых).

    The movement of the herd is taken from the approved ПРИВЕС 18 (total block, row 300, and the groups «коровы откорм»,
    «первотелки»). The gain is valued at the cost solved in 25; the opening stock and the purchased animals at the rates of
    the input block (E33:E34); the culled cows join the fattening group at the cost of the gain (as in the draft)."""
    ws = wb[W26]
    s = q(C25)
    herd = "ПОГОЛОВЬЕ 16"
    ws["B2"] = "СЕБЕСТОИМОСТЬ ЖИВОГО ВЕСА ЖИВОТНЫХ на 2027 год"
    clear_block(ws, 9, "C", 40, "N")
    ws.merge_cells("B10:H10")
    fml(ws, "C9", f"={ref(P18, 'C300')}", "C9", "#,##0.##")  # opening stock: young stock of all ages and fattening animals
    fml(ws, "D9", f"=ROUND({ref(P18, 'D300')}/10,1)", "D9", "0.0")
    fml(ws, "E9", "=ROUND(D9*$E$33,1)", "E9", "0.0")
    for c in "CDE":
        fml(ws, f"{c}11", f"=SUM({c}12:{c}15)", f"{c}11", "0.0")  # SUM skips the "х" of the weight gain row
    fml(ws, "C12", f"={ref(P18, 'E24')}", "C12", "#,##0.##")
    fml(ws, "D12", f"=ROUND({ref(P18, 'F24')}/10,1)", "D12", "0.0")
    fml(ws, "E12", f"={s}!W11", "E12", "0.0")
    put(ws, "C13", "х", "C13")
    fml(ws, "D13", f"=ROUND({ref(P18, 'Z300')}/10,1)", "D13", "0.0")
    fml(ws, "E13", f"={s}!W12", "E13", "0.0")
    fml(ws, "C14", f"={ref(P18, 'E224')}", "C14", "#,##0.##")  # culled cows transferred to the fattening group
    fml(ws, "D14", f"=ROUND({ref(P18, 'F224')}/10,1)", "D14", "0.0")
    fml(ws, "E14", f"=ROUND(D14*{s}!X12/1000,1)", "E14", "0.0")
    fml(ws, "C15", f"={ref(P18, 'G49')}", "C15", "#,##0.##")
    fml(ws, "D15", f"=ROUND({ref(P18, 'H49')}/10,1)", "D15", "0.0")
    fml(ws, "E15", "=ROUND(D15*$E$34,1)", "E15", "0.0")
    fml(ws, "C17", f"={ref(P18, 'M300')}", "C17", "#,##0.##")
    fml(ws, "D17", f"=ROUND({ref(P18, 'N300')}/10,1)", "D17", "0.0")
    fml(ws, "E17", f"=ROUND(D17*{s}!X12/1000,1)", "E17", "0.0")
    for c in "CDE":
        fml(ws, f"{c}16", f"={c}9+{c}11", f"{c}16", "0.0")
        fml(ws, f"{c}18", f"={c}16-{c}17", f"{c}18", "0.0")  # the draft added the opening stock twice
        fml(ws, f"{c}22", f"={c}21", f"{c}22", "0.0")
        put(ws, f"{c}23", 0, f"{c}22", "0.0")
        fml(ws, f"{c}24", f"={c}18-{c}20-{c}21", f"{c}24", "0.0")
    fml(ws, "E19", "=IF(D18=0,0,ROUND(E18/D18,4))", "E19", "0.0000")
    fml(ws, "C20", f"={ref(P18, 'O274')}", "C20", "#,##0.##")  # first-calf heifers pass to the main herd
    fml(ws, "D20", f"=ROUND({ref(P18, 'P274')}/10,1)", "D20", "0.0")
    fml(ws, "E20", "=ROUND(E19*D20,1)", "E20", "0.0")
    fml(ws, "C21", f"=ROUND({ref(P18, 'O300')},0)", "C21", "#,##0.##")
    fml(ws, "D21", f"=ROUND({ref(P18, 'P300')}/10,1)", "D21", "0.0")
    fml(ws, "E21", "=ROUND(E19*D21,1)", "E21", "0.0")
    for r in (9, 11, 12, 13, 14, 15, 16, 17, 18, 20, 21, 22, 23, 24):  # no meat herd: the branch has cattle of the dairy direction only
        for c in "FGH":
            put(ws, f"{c}{r}", 0, f"{c}9", "0.0")
    for c in "FGH":
        put(ws, f"{c}19", "х", f"{c}19")
        put(ws, f"{c}25", "х", f"{c}25")
    fml(ws, "E25", "=IF(D21=0,0,ROUND(E19*1000,1))", "E19", "0.0")  # per tonne: the cost of the sold animals is E19 x D21
    fml(ws, "J9", "=IF(C9=0,0,ROUND(D9/C9*1000,0))", "J9", "0")
    fml(ws, "J17", "=IF(C17=0,0,ROUND(D17/C17*1000,1))", "J9", "0.0")
    sign_block(ws, 26, roles=("zootechnician", "economist"), label_col="B", line_col="D")
    _label(ws, "B30", "Контроль: себестоимость 1 т живого веса, реализованного на мясо, равна таблице 7.4", "B25")
    fml(ws, "E30", f'=IF(ABS(E25-{ref(COST74, "H19")})<=1,"OK","расхождение "&TEXT(E25-{ref(COST74, "H19")},"0.0"))', "E25")
    _label(ws, "B31", "Контроль: реализация на мясо совпадает с 7.5 (тонн живого веса)", "B25")
    fml(ws, "E31", f'=IF(ABS(D21-{ref(REV75, "G20")})<0.05,"OK","расхождение")', "E25")
    _label(ws, "B32", "Контроль: остаток на конец года против ПОГОЛОВЬЕ 16 (молодняк на конец периода), голов", "B25")
    fml(ws, "C32", f"={ref(herd, 'H25')}", "C9", "#,##0.##")
    fml(ws, "E32", '=IF(ABS(C24-C32)<0.01,"OK","расхождение "&TEXT(C24-C32,"0.##")&" гол.")', "E25")
    for addr in ("E30", "E31", "E32"):
        ws[addr].number_format = "General"
    # input block
    _label(ws, "B33", "Стоимость 1 т живого веса скота на начало года, тыс. руб. (уровень плана 2026)", "B25")
    put(ws, "E33", 5.7, "E25", "0.00")
    _label(ws, "B34", "Стоимость покупки 1 т живого веса, тыс. руб. (черновик филиала)", "B25")
    put(ws, "E34", 4.8, "E25", "0.00")
    for addr in ("E33", "E34"):
        ws[addr].fill = INPUT_FILL
    ws.print_area = f"{q(W26)}!$A$1:$H$34"
    return ws


def build_25(wb, a):
    """СЕБЕСТОИМОСТЬ ЖИВОТНОВОДСТВА 25 (7.3): milk, weight gain and the gross output of the livestock industry."""
    ws = wb[C25]
    k26, p18, feed = q(W26), q(P18), q(FEED)
    cost = "#,##0.0"
    ws["B3"] = "7.3 СЕБЕСТОИМОСТЬ ПРОИЗВОДСТВА ПРОДУКЦИИ ЖИВОТНОВОДСТВА на 2027 год"
    # obsolete scratch of the draft (manure balance of the whole herd, references to the profit sheet of the last year's plan)
    ws["S23"] = None
    clear_block(ws, 29, "B", 60, "D")
    clear_block(ws, 28, "T", 28, "Z")
    clear_block(ws, 30, "H", 30, "K")
    ws_f = wb[FEED]
    clear_block(ws_f, 20, "R", 33, "W")
    put(ws, "R8", "коэффициент приведения структуры затрат к себестоимости таблицы 7.4", "P8")
    _wrap(ws, "R8")
    ws.column_dimensions["R"].width = 13
    # output and cost of the products
    # labels of the columns the draft left without headers and the growth column
    _merged_label(ws, "V5:V6", "Валовая продукция в сопоставимых ценах, тыс. руб.", "W5")
    _merged_label(ws, "Y5:Y8", "темп себестоимости единицы реализованной продукции (7.4), 2027 к 2026, %", "X7")
    for r in (9, 11, 12, 17, 19):  # the base of 2026 exists only for the sold production of the calculator
        put(ws, f"Y{r}", "х", "X9")
    for r, src in ((9, 18), (12, 19)):
        fml(ws, f"Y{r}", f'=IF(OR({ref(COST74, f"E{src}")}=0,{ref(COST74, f"H{src}")}=0),"х",ROUND({ref(COST74, f"H{src}")}/'
                        f'{ref(COST74, f"E{src}")}*100,1))', "X9", "0.0")
    fml(ws, "U9", f"={ref(S68, 'E8')}", "U9", "#,##0.00")  # the gross yield of the form, as in the summary form 6.8
    fml(ws, "V9", f"={ref(VP, 'K9')}", "V9", "#,##0.0")
    fml(ws, "W9", f"={ref(COST74, 'I18')}", "W9", cost)  # milk: annual cost of the calculator
    fml(ws, "X9", "=IF(U9=0,0,ROUND(W9/U9*1000,0))", "X9", "#,##0")
    fml(ws, "U10", f"={ref(P18, 'E24')}", "U10", "#,##0.##")
    fml(ws, "U11", f"=ROUND({ref(P18, 'F24')}/10,1)", "U11", "0.0")
    fml(ws, "V11", "=ROUND(U11*Z11/1000,1)", "V11", "#,##0.0")
    fml(ws, "W11", "=ROUND(W9/9,1)", "W11", cost)  # new-born calves: 10 % of the herd cost against 90 % of the milk (draft)
    fml(ws, "X11", "=IF(U11=0,0,ROUND(W11/U11*1000,0))", "X11", "#,##0")
    fml(ws, "U12", f"={ref(P18, 'Z300')}/10", "U12", "0.0")
    fml(ws, "V12", f"={ref(VP, 'K10')}", "V12", "#,##0.0")
    # the cost of the gain is solved so that the average cost of the live weight of 26 equals the calculator (7.4!H19)
    fml(ws, "W12", f"=ROUND(({ref(COST74, 'H19')}*{k26}!D18/1000-{k26}!E9-W11-{k26}!E15)/(1+{k26}!D14/U12),1)", "W12", cost)
    fml(ws, "X12", "=IF(U12=0,0,ROUND(W12/U12*1000,0))", "X12", "#,##0")
    for addr in ("V10", "W10", "X10", "V14", "W14", "X14"):
        put(ws, addr, "х", addr)
    # by-products (manure) of the calculation block of the draft
    fml(ws, "P12", "=ROUND(G37,1)", "P12", cost)
    fml(ws, "P13", "=ROUND(I42*G36/1000000,1)", "P12", cost)
    fml(ws, "C12", "=W9+W11+P12", "C12", cost)  # milk 90 % + new-born calves 10 % of the cost net of by-products
    fml(ws, "C13", "=W12+P13", "C13", cost)
    # structure of the costs by elements before the scaling (rows 28-29): norms of the draft, feeds from the feed sheet
    _label(ws, "B26", "Расчёт структуры затрат по элементам до приведения к таблице 7.4 (корма — из расчёта потребности в кормах)", "B17")
    for col, name in zip(("B",) + ELEMENTS + ("R", "S"), ("Группа животных",) + ELEMENT_NAMES + ("итого", "коэффициент")):
        put(ws, f"{col}27", name)
        style_header(ws, f"{col}27")
        _wrap(ws, f"{col}27")
    _label(ws, "B28", "основное стадо молочного скота", "B12")
    _label(ws, "B29", "животные на выращивании и откорме", "B13")
    base = {
        28: {"E": "=1722.33*0.9", "G": f"={feed}!E15", "H": "=431.7*0.9", "I": 91, "J": "=101*0.7", "K": "=335*0.9", "L": "=680*0.8",
             "N": "=237.6*0.9", "O": 2},
        29: {"E": "=515.9*0.9", "G": f"={feed}!E31", "H": 9, "I": 10, "J": 122, "K": 13, "L": "=366*0.9", "N": 57, "O": 1},
    }
    for r, cells in base.items():
        cells["F"] = f"=ROUND(E{r}*{a.a('contrib_rate')},1)"  # social contributions: the rate of the whole plan
        for col, val in cells.items():
            (fml if isinstance(val, str) else put)(ws, f"{col}{r}", val, f"{col}27", cost)
        fml(ws, f"M{r}", f"=N{r}+O{r}" + ("+15" if r == 29 else ""), f"M{r}", cost)  # other costs = veterinary drugs + spare parts (+15)
        fml(ws, f"R{r}", "=" + "+".join(f"{c}{r}" for c in ELEMENTS[: 9]), f"R{r}", cost)
        fml(ws, f"S{r}", f"=IF(R{r}=0,0,C{r - 16}/R{r})", f"S{r}", "0.000")
    for r, src in ((12, 28), (13, 29)):
        fml(ws, f"R{r}", f"=S{src}", "R12", "0.000")
        for col in ELEMENTS:
            fml(ws, f"{col}{r}", f"=ROUND({col}{src}*$R${r},1)", f"{col}{r}", cost)
    for r in (14, 15, 16):  # no meat herd and no other livestock industries
        for col in "CDEFGHIJKLMNOP":
            put(ws, f"{col}{r}", 0, f"C{r}", cost)
        for col in "UVWX":
            put(ws, f"{col}{r}", "х", f"C{r}")
    for col in "UVW":
        fml(ws, f"{col}17", f"={col}9+{col}11+{col}12", f"{col}17", cost)
    fml(ws, "X17", "=IF(U17=0,0,ROUND(W17/U17*1000,0))", "X17", "#,##0")
    ws["S17"] = "молоко, приплод и прирост"
    fml(ws, "U19", "=U9+U11+U12", "U19", cost)
    fml(ws, "X19", "=IF(U19=0,0,ROUND(W19/U19*1000,0))", "X17", "#,##0")
    ws_f["F28"] = f"={q(C25)}!X9"  # milk fed to the young stock: at the cost of the milk
    ws_f["F28"].number_format = "#,##0"
    for col in "CE":  # the "total" block of the draft summed rounded rows and lost salt and chalk of both blocks
        ws_f[f"{col}46"] = f"={col}15+{col}31"
    _label(ws, "B31", "Справочно: побочная продукция (навоз)", "B17")
    sign_block(ws, 21, roles=("zootechnician", "economist"), label_col="B", line_col="E")
    ws.print_area = f"{q(C25)}!$B$2:$Y$23"
    return ws


def build_mtz24(wb):
    """РАСЧЕТ МТЗ (животноводство): material costs by element from the cost sheet 25; even over the year."""
    ws = wb[MTZ24]
    ws.sheet_state = "visible"
    s = q(C25)
    ws["B2"] = "РАСЧЕТ МАТЕРИАЛЬНЫХ ЗАТРАТ ПРОДУКЦИИ ЖИВОТНОВОДСТВА на 2027 год"
    ws["E4"], ws["H4"] = "2024г. (оценка)", "2027г. (план)"  # the draft form was «2014 г. (оценка) / 2025 г. (план)»: E-G are its typed values
    ws["B27"] = ("Примечание: оценка 2026 г. в разрезе элементов материальных затрат животноводства в исходных данных отсутствует — "
                 "графы E–G приведены по последней доступной структуре, темп роста к оценке 2026 г. не рассчитывается. Затраты 2027 г. — по форме 25; "
                 "по кварталам распределены равномерно.")
    ws["B27"].font = Font(name="Times New Roman", size=9, italic=True)
    ws["B27"].alignment = Alignment(wrap_text=True, vertical="top")
    ws.merge_cells("B27:T28")
    ws.print_area = f"{q(MTZ24)}!$B$1:$T$28"
    for r in range(10, 21):  # VAT rate used in the total with VAT of the draft
        put(ws, f"D{r}", 20, "D9", "0")
    for addr, guard in (("E8", "F8"), ("F12", "E12")):  # price per unit of the base-year block
        c = ws[addr]
        if isinstance(c.value, str) and c.value.startswith("="):
            c.value = f"=IF({guard}=0,0,{c.value[1:]})"
    clear_block(ws, 7, "X", 14, "Z")  # scratch
    clear_block(ws, 7, "J", 24, "T")
    for addr, f in (("J8", f"={s}!G10"), ("J9", f"={s}!N10"), ("J10", "=J11+J12+J13"), ("J11", "=ROUND(H11*I11/1000,2)"),
                    ("J12", f"={s}!K10-J11"), ("J13", 0), ("J14", f"={s}!J10"),
                    ("J15", "=ROUND((J14-J16-J17*1.05)/1.05,2)"),  # diesel is the remainder: the lubricants are 5 % of diesel and gasoline
                    ("J16", "=ROUND(H16*I16,2)"), ("J17", "=ROUND(H17*I17,2)"), ("J18", "=ROUND((J15+J17)*0.05,2)"),
                    ("J19", f"={s}!H10"), ("J20", f"={s}!M10-{s}!N10"),
                    ("J21", "=J8+J9+J10+J14+J20+J19"),
                    ("J23", "=ROUND(J8*D8/100+J9*D9/100+(J10+J14+J19+J20)*D10/100,2)"), ("J24", "=J21+J23")):
        (fml if isinstance(f, str) else put)(ws, addr, f, "J8", "0.00")
    for addr in ("H12", "I12"):  # electricity comes from the cost sheet 25
        put(ws, addr, "х", addr)
    for r in (8, 9, 10, 13, 14, 16, 17, 18, 21, 22, 23):
        put(ws, f"K{r}", "х", "K8")
    for r in (12, 15, 19, 20, 24):
        put(ws, f"K{r}", "х", "K8")  # no growth: the base is the last available structure, not the estimate of 2026
    for vc, pc, qc, share in (("N", "L", "M", 0.25), ("Q", "O", "P", 0.5), ("T", "R", "S", 0.75)):
        for r in (8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 23, 24):
            put(ws, f"{pc}{r}", "х", "L8")
            put(ws, f"{qc}{r}", "х", "M8")
            fml(ws, f"{vc}{r}", f"=ROUND(J{r}*{share},2)", "N8", "0.00")
    ws["F25"] = "А.С. Подберезский"
    return ws


def _feed_line(ws, r, tpl_row):
    """A feed line of ТАБЛИЦА 29: what is used (the requirement, unless the stock and the receipts are shorter), the coverage
    and the closing stock. `tpl_row` gives the style for the cells that were empty in the draft."""
    g = f'=IF(N(C{r})=0,0,MIN(C{r},N(E{r})+F{r}))'
    fml(ws, f"G{r}", g, f"G{tpl_row}", "0.0")
    fml(ws, f"H{r}", f'=IF(N(C{r})=0,0,ROUND(N(D{r})*G{r}/C{r},2))', f"H{tpl_row}", "0.00")
    fml(ws, f"J{r}", f'=IF(N(C{r})=0,"х",ROUND(MIN(100,(N(E{r})+F{r})/C{r}*100),1))', f"J{tpl_row}", "0.0")
    fml(ws, f"L{r}", f"=N(E{r})+F{r}-G{r}-N(K{r})", f"L{tpl_row}", "0.0")


def build_feed_security(wb):
    """ТАБЛИЦА 29 (обеспеченность скота кормами): the requirement — РАСЧЕТ ПОТРЕБНОСТИ В КОРМАХ; the opening stock, the harvest
    and the purchases — БАЛАНС ПРОДУКЦИИ РАСТЕН. 17. In the draft «израсходовано» equalled «требуется», so the coverage was
    100 % for every feed whatever the stock; here it is calculated."""
    ws = wb[T29]
    ws["B3"] = "на 2027 год; тонн — в натуре и в кормовых единицах"
    ws["B3"].font = Font(name="Times New Roman", size=11, italic=True)
    for r, (nat, units, bal) in T29_FEEDS.items():
        t = 10 if r == 11 else r  # зерносенаж: the cells of the requirement were empty in the draft
        fml(ws, f"C{r}", f"={ref(FEED, nat)}", f"C{t}", "0.0")
        fml(ws, f"D{r}", f"={ref(FEED, units)}", f"D{t}", "0.00")
        if bal:
            fml(ws, f"E{r}", f"={ref(BAL, f'C{bal}')}", f"E{t}", "0.0")
            fml(ws, f"F{r}", f"={ref(BAL, f'D{bal}')}+{ref(BAL, f'E{bal}')}", f"F{t}", "0.0")
        elif r == 7:
            fml(ws, f"F{r}", f"=C{r}", f"F{t}", "0.0")  # compound feed: the grain of the recipes and the purchased ingredients
        _feed_line(ws, r, t)
    for r, lines in T29_GROUPS.items():
        a, b = lines[0], lines[-1]
        for col in "CDEFGHKL":
            fml(ws, f"{col}{r}", f"=SUM({col}{a}:{col}{b})", f"{col}{r}")
        fml(ws, f"J{r}", f'=IF(N(C{r})=0,"х",ROUND(MIN(100,(N(E{r})+F{r})/C{r}*100),1))', f"J{r}", "0.0")
    put(ws, "B21", "Итого кормовых единиц, т к. е.", "B20")
    ws["B21"].font = Font(name="Times New Roman", size=11, bold=True)
    fml(ws, "D21", "=D6+D9+D13+D17+D19", "D20", "0.00")
    fml(ws, "H21", "=H6+H9+H13+H17+H19", "D20", "0.00")
    fml(ws, "J21", '=IF(N(D21)=0,"х",ROUND(H21/D21*100,1))', "J20", "0.0")
    ws["B22"] = ("Примечание: потребность — РАСЧЕТ ПОТРЕБНОСТИ В КОРМАХ; запас на начало года, заготовка и покупка (сено: недостающее до "
                 "потребности) — БАЛАНС ПРОДУКЦИИ РАСТЕН. 17; комбикорм — зерно урожая 2027 г. по рецепту и покупные компоненты; "
                 "зелёные корма — выпас и подкормка, в потребности по рационам не учтены. Переваримый протеин и выдача кормов "
                 "работникам — в исходных данных отсутствуют. Обеспеченность = (запас + заготовка и покупка) / потребность, не выше 100 %.")
    ws["B22"].font = Font(name="Times New Roman", size=9, italic=True)
    ws["B22"].alignment = Alignment(wrap_text=True, vertical="top")
    ws.merge_cells("B22:L22")
    ws.row_dimensions[22].height = 72
    sign_block(ws, 24, roles=("zootechnician", "economist"), label_col="B", line_col="E")
    ws.print_area = f"{q(T29)}!$B$1:$L$27"
    return ws


def build_feed_rate(wb, fx_obj):
    """ТАБЛИЦА 28 (расход кормов на 1 ц продукции): the plan — РАСЧЕТ ПОТРЕБНОСТИ В КОРМАХ; the estimate of 2026 — the unit rates
    of the draft times the output of the estimate of 2026 (in the draft the «2026» totals were taken from the requirement of
    2027). Adds the totals of 2027 and the growth of the unit rate."""
    ws = wb[T28]
    ws["B3"] = ("Расход на 1 ц продукции — кормовых единиц на 1 т продукции. Оценка 2026 года — удельный расход проекта бизнес-плана, "
                "итоги — на валовый надой и валовой привес оценки 2026 года (К_ФАКТ 2026); план 2027 года — РАСЧЕТ ПОТРЕБНОСТИ В КОРМАХ.")
    ws["B3"].font = Font(name="Times New Roman", size=9, italic=True)
    ws["B3"].alignment = Alignment(wrap_text=True, vertical="top")
    ws.merge_cells("B3:G3")
    ws.row_dimensions[3].height = 40
    ws["C4"] = "Расход кормов всех видов в 2026 г. (оценка), т к. е."
    put(ws, "F4", "Расход кормов всех видов в 2027 г. (план), т к. е.", "C4")
    ws.merge_cells("F4:F5")
    put(ws, "G4", "2027 к 2026, % (на 1 ц продукции)", "C4")
    ws.merge_cells("G4:G5")
    for r, (fact, total) in T28_ROWS.items():
        fml(ws, f"C{r}", f"=ROUND(N(D{r})*{fx(fx_obj, fact)},3)", "C6", "0.00")
        fml(ws, f"F{r}", f"={ref(FEED, total)}", "C6", "0.00")
        fml(ws, f"G{r}", f'=IF(OR(N(D{r})<=0,N(E{r})<=0),"х",ROUND(E{r}/D{r}*100,1))', "D6", "0.0")
        ws[f"G{r}"].font = Font(name="Times New Roman", size=12)  # the typed rates of the draft are italic; the growth is not
    for col, width in (("F", 16), ("G", 11)):
        ws.column_dimensions[col].width = width
    clear_block(ws, 11, "B", 11, "C")  # the typed signature line of the draft -> the standard block
    sign_block(ws, 11, roles=("director", "zootechnician", "economist"), label_col="B", line_col="D")
    ws.print_area = f"{q(T28)}!$B$1:$G$16"
    return ws
