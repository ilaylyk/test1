"""Summary forms: ОСНОВНЫЕ ПОКАЗАТЕЛИ 6.8, ТАБЛИЦА 13 (16-1) and the gross output sheet ВП2026."""
from copy import copy

from openpyxl.styles import Font

from .common import ASM, q, ref, sign_block
from .core import M77, PLAN77, Q75, REV75, clear_block, fml, put
from .labor import T37
from .sources import fx

S68, T13, VP = "ОСНОВНЫЕ ПОКАЗАТЕЛИ 6.8", "ТАБЛИЦА 13", "ВП2026"
R4, M19, P16, P17, S20 = "РАСТЕНИЕВОДСТВО 4", "МОЛОКО 19", "ПОГОЛОВЬЕ 16", "ПРИПЛОД 17", "СВОД ПРОИЗВОДСТВО 20"
P18, ZAKL = "ПРИВЕС 18", "ЗАГОТОВКА  КОРМОВ КОРМОЕДИНИЦ"
# the production indicators of the form (the annual figures of the summary forms): row -> (key, sheet of the programme, cell of the
# year, cells of the quarters / of the pattern of the months). The quarters and the months keep the pattern of the programme.
FORM_ROWS_68 = {8: ("milk_total", M19, "K26", ("K11", "K16", "K21")), 9: ("milk_yield", M19, "G26", ("G11", "G16", "G21")),
                13: ("adg", P18, "X300", ("X285", "X290", "X295")), 14: ("milk_sold", M19, "O26", ("O11", "O16", "O21"))}
FORM_ROWS_13 = {12: ("milk_total", M19, "$K$26"), 13: ("milk_yield", M19, "$G$26"), 18: ("adg", P18, "$Y$298"),
                19: ("milk_sold", M19, "$O$26")}
VP_SRC_SHEET = "ДЕКАБРЬ ожидаемое"  # the expected gross output of the branch: December and January–December on one sheet
VP_LIV, VP_CROPS = (9, 10), tuple(range(14, 39))  # the products of ВП2026 by industry (the sums stand below / between them)
VP_OTHER_SHARE = 0.016  # the other production of livestock: the share of the expected gross output of the branch
NO_PLAN_ROWS = (21, 22, 27, 29, 34)  # the rows of ВП2026 filled in the estimate of 2026 only (the plan shows them under other names)
# ТАБЛИЦА 13: month columns, cumulative columns (February..December), quarter ends
TM = ["G", "H", "J", "L", "N", "P", "R", "T", "V", "X", "Z", "AB"]
TC = [None, "I", "K", "M", "O", "Q", "S", "U", "W", "Y", "AA", "AC"]
TQ = ["K", "Q", "W", "AC"]
HELP_2026 = 5900  # funds allocated to the branch by the parent company, 2026 estimate (source file)
DEBTS_2026 = {"payables": 880, "receivables": 775}  # year-end 2026 estimate (source file)
INVEST_2026 = 7524  # investments 2026 estimate (source file)
ROWS_68 = {41: 8, 43: 6, 45: 8, 46: 9, 47: 11, 49: 30, 50: 25, 51: 7, 52: 27}  # 6.8 row -> ТРУД 37 / ПРИБЫЛЬ 54 row


def _cum(a, key: str, i: int) -> str:
    """Assumptions monthly row, cumulative through quarter i (0..3)."""
    r = a.row[key]
    return f"SUM({q(ASM)}!$C${r}:${'EHKN'[i]}${r})"


# ----------------------------------------------------------------------------------------------
def build_68(wb, a, fx_obj):
    from .labor import P54
    ws = wb[S68]
    ws["D3"], ws["E3"], ws["J3"] = "Факт 2026 год (оценка)", "План на 2027 год", "Темп роста план 2027 к оценке 2026, % или (+;-), п.п."
    # production: the gain of the estimate of 2026 (the production sheets keep the plan figures)
    fml(ws, "D12", fx(fx_obj, "gain"), "D12", "0.0")
    for col in "DEFGHI":  # flax is not grown
        put(ws, f"{col}20", 0, f"{col}21", "0")
    put(ws, "J20", "х", "J21")
    put(ws, "J27", "х", "J28")
    ws["C42"], ws["C48"], ws["C52"] = "тыс.руб/чел", "тыс.руб", "руб."
    for r in range(39, 63):
        ws.row_dimensions[r].hidden = False

    def line(r, d, e, quarters, fmt="0.0"):
        writer = fml if isinstance(d, str) else put
        writer(ws, f"D{r}", d, f"D{r}", fmt)
        fml(ws, f"E{r}", e, f"E{r}", fmt)
        for col, f in zip("FGHI", quarters):
            fml(ws, f"{col}{r}", f, f"{col}{r}", fmt)
        fml(ws, f"J{r}", f'=IF(OR(N(D{r})<=0,N(E{r})<0),"х",ROUND(E{r}/D{r}*100,1))', f"J{r}", "0.0")  # a ratio of a non-positive base is "х"

    clear_block(ws, 38, "K", 62, "M")  # scratch to the right of the table
    for r in (39, 44):  # empty auxiliary rows of the old layout
        clear_block(ws, r, "A", r, "M")
        ws.row_dimensions[r].hidden = True

    # gross output: current prices from the monthly value-added structure, comparable prices from the ВП2026 sheet
    line(38, fx(fx_obj, "vp_cur"), "=" + _cum(a, "vp_cur_m", 3),
         ["=" + _cum(a, "vp_cur_m", qi) for qi in range(4)])
    line(40, ref(VP, "I40"), ref(VP, "K40"), [f"=ROUND($E$40*{c}38/$E$38,1)" for c in "FGH"] + ["=E40"])
    # the production indicators of the form: the years are its figures, the quarters keep the pattern of the programme sheets
    for r, (key, sheet, year_cell, cells) in FORM_ROWS_68.items():
        quarters = [f"=ROUND($E{r}*N({ref(sheet, c)})/N({ref(sheet, year_cell)}),1)" for c in cells]
        line(r, a.f(key, 2026), a.f(key, 2027), quarters + [f"=E{r}"], "0" if r == 13 else "0.0")
    for col in "DE":  # the area under corn for silage: the estimate of the branch file (775 ha) differs from the form (725 ha)
        fml(ws, f"{col}24", a.f("corn_silage", 2026 if col == "D" else 2027), f"{col}24", "0")
    for r, key, fmt in ((35, "feed_total", "0"), (36, "feed_head", "0.0")):  # feed units: the figures of the form
        fml(ws, f"D{r}", a.f(key, 2026), f"D{r}", fmt)
        fml(ws, f"E{r}", a.f(key, 2027), f"E{r}", fmt)
        fml(ws, f"I{r}", f"=E{r}", f"I{r}", fmt)
    for col in "GH":  # the half-year and the nine months: the structure of the draft formulas at the level of the form
        body = ws[f"{col}35"].value
        fml(ws, f"{col}35", f"=ROUND($E$35*({body[1:]})/N({ref(ZAKL, 'D10')}),1)", f"{col}35", "0")
        fml(ws, f"{col}36", f"=ROUND($E$36*{col}35/$E$35,1)", f"{col}36", "0.0")
    # labour and financial indicators: 2026 estimate / 2027 plan / quarters of ТРУД 37 and ПРИБЫЛЬ 54
    for r, src in ROWS_68.items():
        sheet = T37 if r in (41, 51, 52) else P54
        line(r, ref(sheet, f"D{src}"), ref(sheet, f"E{src}"), [ref(sheet, f"{c}{src}") for c in "FGH"] + [f"=E{r}"])
    for col in "DEFGHI":
        fml(ws, f"{col}42", f"={col}40/{col}41", f"{col}42", "0.0")
    fml(ws, "D53", fx(fx_obj, "rev_emp"), "D53", "0.0")
    for col in "EFGH":
        fml(ws, f"{col}53", f"=ROUND({col}43/{col}51,1)", f"{col}53", "0.0")
    fml(ws, "I53", "=E53", "I53", "0.0")
    fml(ws, "J53", "=ROUND(E53/D53*100,1)", "J53", "0.0")
    line(48, ref(REV75, "F23"), ref(REV75, "U23"), [ref(REV75, f"{c}23") for c in Q75[:3]] + ["=E48"])
    fml(ws, "J49", '=IF(OR(N(D49)=0,N(E49)=0),"х",ROUND(E49-D49,1))', "J49", "+0.0;-0.0;0.0")  # rate: p.p.
    # receivables / payables at quarter ends, funds of the parent company, value added and investments: from ТАБЛИЦА 13
    line(54, DEBTS_2026["receivables"], ref(T13, "E103"), [ref(T13, f"{c}103") for c in TQ[:3]] + ["=E54"], "#,##0")
    line(55, DEBTS_2026["payables"], ref(T13, "E99"), [ref(T13, f"{c}99") for c in TQ[:3]] + ["=E55"], "#,##0")
    line(57, HELP_2026, ref(T13, "E107"), [ref(T13, f"{c}107") for c in TQ[:3]] + ["=E57"], "#,##0")
    for r, src in ((58, 57),):
        line(r, f"=D{src}", f"=E{src}", [f"={c}{src}" for c in "FGH"] + [f"=E{r}"], "#,##0")
    put(ws, "D59", 0, "D59", "#,##0")
    for col, src_col in zip("EFGH", "E" + "".join(TQ[:3])):
        fml(ws, f"{col}59", ref(T13, f"{src_col}109"), f"{col}59", "#,##0")
    fml(ws, "I59", "=E59", "I59", "#,##0")
    put(ws, "J59", "х", "J58")
    for r, src, num, label, unit in ((60, 64, 42, "Добавленная стоимость на одного работающего", "тыс.руб/чел"),
                                     (61, 106, 43, "Инвестиции в основной капитал", "тыс.руб")):
        for col in "ABCDEFGHIJ":
            ws[f"{col}{r}"]._style = copy(ws[f"{col}53"]._style)
        ws[f"A{r}"], ws[f"B{r}"], ws[f"C{r}"] = num, label, unit
        ws.row_dimensions[r].height = 30
        line(r, ref(T13, f"D{src}"), ref(T13, f"E{src}"), [ref(T13, f"{c}{src}") for c in TQ[:3]] + [f"=E{r}"])
    clear_block(ws, 62, "A", 67, "M")
    sign_block(ws, 63)
    for r, num in zip((38, 40, 41, 42, 43, 45, 46, 47, 48, 49, 50, 51, 52, 53, 54, 55, 56, 57, 58, 59, 60, 61),
                      (30, 31, 32, 33, 34, 35, 36, 37, 38, 39, 40, 41, 42, 43, 44, 45, 46, 47, "47.1", "47.2", 48, 49)):
        ws[f"A{r}"] = num  # consecutive numbering of the financial block (the source had duplicates)
    ws.column_dimensions["K"].width = 16
    ws.print_area = f"{q(S68)}!$A$1:$J$67"
    return ws


# ----------------------------------------------------------------------------------------------
def build_vp(wb, a, fx_obj, vp_path):
    """ВП2026: comparable-price gross output.

    The comparable prices and the quantities of December and of the year of the estimate of 2026 come from the expected gross
    output of the branch (its December sheet); the quantities of the plan of 2027 follow the production programme (milk — the
    form). The plan by product = the quantity x the comparable price x the index of the industry (the indices of the assumptions
    bring the industries to the gross output of the form: 103 % to the estimate). Stale external links of the draft are removed."""
    from openpyxl import load_workbook

    ws = wb[VP]
    src = load_workbook(vp_path, data_only=True)[VP_SRC_SHEET]
    ws["A3"] = 'ПЛАНИРУЕМАЯ ВАЛОВАЯ ПРОДУКЦИЯ В СОПОСТАВИМЫХ ЦЕНАХ ПО ФИЛИАЛУ "БУБНЫ" на 2027 год'
    ws["C7"], ws["E7"], ws["H7"], ws["J7"] = "2025", "2026 (оценка)", "2026 год (оценка)", "2027 год (план)"
    ws["J10"] = f"={ref(S20, 'E21')}"  # продукция выращивания КРС: the same source as СВОД ПРОИЗВОДСТВО 20
    ws["J9"] = f"={ref(S68, 'E8')}"  # milk: the gross yield of the form (the summary form 6.8)
    ws["K13"] = "=K11+K12"
    ws["A12"], ws["I12"], ws["K12"] = f"Прочая продукция ({VP_OTHER_SHARE * 100:.1f}".replace(".", ",") + "%)", \
        f"=I11*{VP_OTHER_SHARE}", f"=K11*{VP_OTHER_SHARE}"
    for r in VP_LIV + VP_CROPS:
        price = src[f"B{r}"].value
        if isinstance(price, (int, float)):
            ws[f"B{r}"] = price
        for col, src_col in (("C", "C"), ("E", "E"), ("H", "J")):  # December 2025, December 2026, January–December 2026
            v = src[f"{src_col}{r}"].value
            ws[f"{col}{r}"] = v if isinstance(v, (int, float)) else 0
        ws[f"I{r}"] = f"=H{r}*B{r}/1000"
        idx = a.a("vp_idx_liv" if r in VP_LIV else "vp_idx_crop")
        ws[f"K{r}"] = f"=J{r}*B{r}*{idx}/1000"
    # soya stands in two rows of the source table (rows 19 and 34): the quantity of the estimate of 2026 is summed up in the first one
    ws["H19"] = sum(v for v in (src[c].value for c in ("J19", "J34")) if isinstance(v, (int, float)))
    ws["I19"] = "=H19*B19/1000"
    ws["H34"] = ws["I34"] = 0
    ws["A41"] = ("План 2027 года по видам продукции: количество × сопоставимая цена × индекс отрасли; индексы доводят валовую "
                 "продукцию растениеводства и животноводства до темпа роста по форме сх (103 % к оценке 2026 года).")
    ws["A41"].font = Font(name="Times New Roman", size=9, italic=True)
    for r in list(range(9, 41)) + list(range(62, 94)):  # growth rates of both tables guarded against zero bases
        for col, num, den in (("G", "F", "D"), ("L", "K", "I")):
            c = ws[f"{col}{r}"]
            if isinstance(c.value, str) and c.value.startswith("="):
                c.value = f'=IF({den}{r}=0,"х",{num}{r}/{den}{r}*100)'
    for r in range(9, 41):  # the plan of 2027 against the estimate: rounded to 0,1 as the growth cells of the other forms; «х» unless
        ws[f"L{r}"] = f'=IF(OR(N(I{r})<=0,N(K{r})<=0),"х",ROUND(K{r}/I{r}*100,1))'  # both figures are positive
    for r in NO_PLAN_ROWS:  # the products of the estimate of 2026 that the plan shows under other names: no growth rate
        ws[f"L{r}"] = "х"
    for addr in ("J14", "J18", "J21", "J28", "J32", "J37"):  # the plan of 2027: the draft referred to a workbook of 2025
        ws[addr] = 0
    clear_block(ws, 42, "D", 42, "D")
    ws["A42"], ws["J42"] = "Директор филиала", "А.В. Дюрдь"
    ws["A46"], ws["J46"] = "Ведущий экономист", "А.С. Подберезский"
    return ws


# ----------------------------------------------------------------------------------------------
def build_13(wb, a, fx_obj):
    ws = wb[T13]
    clear_block(ws, 1, "AD", 121, "BB")  # obsolete scratch to the right of the table (contains #REF! formulas)
    # 2026 estimate of the production block: the 2026 columns of the production sheets (same basis as the 2027 plan)
    prod_2026 = {
        9: f"={ref(P16, 'C7')}", 11: f"={ref(P16, 'K7')}", 12: f"={ref(M19, 'J26')}", 13: f"={ref(M19, 'F26')}",
        14: f"=ROUND({ref(S20, 'D23')}/{ref(S20, 'D22')}*3.6,2)", 15: f"={ref(P17, 'M24')}",
        16: f"={fx(fx_obj, 'gain')}", 17: f"={fx(fx_obj, 'grow')}", 18: f"={fx(fx_obj, 'adg')}",
        19: f"={fx(fx_obj, 'milk_sold')}", 20: f"={fx(fx_obj, 'meat_sold')}",
        22: f"={ref(R4, 'C6')}", 23: f"={ref(R4, 'C23')}", 24: f"={ref(R4, 'C21')}",
        25: f"={ref(R4, 'C19')}+{a.f('corn_silage', 2026)}", 26: f"={ref(R4, 'C32')}", 27: f"={ref(R4, 'C27')}",
        28: f"={ref(R4, 'D6')}", 29: f"={ref(R4, 'D23')}", 30: f"={ref(R4, 'C32')}", 31: f"={ref(R4, 'D27')}",
        32: f"={ref(R4, 'D19')}", 33: f"={ref(R4, 'D38')}",
        34: f"={ref(R4, 'E6')}", 35: f"={ref(R4, 'E23')}", 36: f"={ref(R4, 'E19')}",
        37: f"={ref(R4, 'E64')}", 38: f"={ref(R4, 'E66')}", 39: f"={ref(R4, 'E65')}", 40: f"={ref(R4, 'E67')}",
    }
    for r, f in prod_2026.items():
        fml(ws, f"D{r}", f, f"D{r}", "0.00" if r == 14 else ("0.0" if r in (16, 17, 20, 28, 29, 30, 31, 32, 33) else "#,##0"))
    fml(ws, "E14", f"=ROUND({ref(S20, 'E23')}/{ref(S20, 'E22')}*3.6,2)", "E14", "0.00")
    fml(ws, "E22", f"={ref(R4, 'H6')}", "E22", "#,##0")  # cereals and legumes as a whole, as in 6.8
    fml(ws, "AB19", ref(M19, "O24"), "AB20", "0.0")
    for r in prod_2026:
        fml(ws, f"F{r}", f'=IF(OR(N(D{r})<=0,N(E{r})<=0),"х",ROUND(E{r}/D{r}*100,1))', f"F{r}", "0.0")
    # the production indicators of the form: the years are its figures, the months keep the pattern of the programme sheets
    for r, (key, sheet, annual) in FORM_ROWS_13.items():
        for col, year in (("D", 2026), ("E", 2027)):
            fml(ws, f"{col}{r}", a.f(key, year), f"{col}{r}", "0.0")
        for c in TM + TC[1:]:
            f = ws[f"{c}{r}"].value
            if isinstance(f, str) and f.startswith("=") and "!" in f:
                ws[f"{c}{r}"] = f"=$E{r}*N({f[1:]})/N({ref(sheet, annual)})"

    # header of the last two columns (December, year): the look of the neighbouring header cells
    for tl, tpl, text in (("AB6", "Z6", "дек"), ("AC6", "AA6", "январь-декабрь"), ("AB42", "Z42", "=AB6"), ("AC42", "AA42", "=AC6"),
                          ("AB88", "Z88", "=AB6"), ("AC88", "AA88", "=AC6")):
        ws[tl]._style = copy(ws[tpl]._style)
        ws[tl] = text
        letters = tl.rstrip("0123456789")
        ws.merge_cells(f"{tl}:{letters}{int(tl[len(letters):]) + 1}")
    for rng in ("G5:AA5", "G41:AA41", "G87:AA87"):  # titles of the plan part span all month columns
        ws.unmerge_cells(rng)
        ws.merge_cells(rng.replace("AA", "AC"))

    clear_block(ws, 45, "D", 109, "AC")
    for r in (47, 48, 49, 50, 58, 59, 92, 93, 94):  # auxiliary rows of the old plan (2020–2024 comparisons)
        clear_block(ws, r, "A", r, "AC")

    def growth(r, diff=False):
        f = f"=ROUND(E{r}-D{r},1)" if diff else f'=IF(OR(N(D{r})<=0,N(E{r})<=0),"х",ROUND(E{r}/D{r}*100,1))'
        fml(ws, f"F{r}", f, f"F{r}", "0.0")

    def year(r, f, fmt="0.0"):
        fml(ws, f"D{r}", f, f"D{r}", fmt)

    def flow(r, fn, fmt="0.0"):
        """Month columns from fn(i, col); cumulative columns sum the months; E = year."""
        for i, m in enumerate(TM):
            fml(ws, f"{m}{r}", fn(i, m), f"G{r}", fmt)
            if i:
                left = TM[i - 1] if i == 1 else TC[i - 1]
                fml(ws, f"{TC[i]}{r}", f"={left}{r}+{m}{r}", f"G{r}", fmt)
        fml(ws, f"E{r}", f"=AC{r}", f"E{r}", fmt)

    def stock(r, fn, fmt="#,##0"):
        """Month-end values in G, I, K, ..., AA, AB (as in the source form); E = December."""
        cols = ["G"] + TC[1:11] + ["AB"]
        for i, m in enumerate(cols):
            fml(ws, f"{m}{r}", fn(i, m), f"G{r}", fmt)
        fml(ws, f"E{r}", f"=AB{r}", f"E{r}", fmt)

    def avg(r, fn, fmt="0.0"):
        """Monthly averages (headcount): month columns from fn(i, col), cumulative columns = running average."""
        for i, m in enumerate(TM):
            fml(ws, f"{m}{r}", fn(i, m), f"G{r}", fmt)
            if i:
                fml(ws, f"{TC[i]}{r}", f"=AVERAGE({','.join(x + str(r) for x in TM[:i + 1])})", f"G{r}", fmt)
        fml(ws, f"E{r}", f"=AC{r}", f"E{r}", fmt)

    def cells(r, tpl, fmt="0.0"):
        """Every month and cumulative column: tpl.format(c=column); E = year cumulative."""
        for c in TM + TC[1:]:
            fml(ws, f"{c}{r}", "=" + tpl.format(c=c), f"G{r}", fmt)
        fml(ws, f"E{r}", f"=AC{r}", f"E{r}", fmt)

    def p77(row):
        return lambda i, m: ref(PLAN77, f"{M77[i]}{row}")

    def bridge(key):
        return lambda i, m: f"{a.q(key, i // 3)}/3"

    rev, tax, cost = p77(33), p77(40), p77(35)
    vp_total = ref(VP, "K40")
    # gross output, production volume
    flow(45, lambda i, m: a.m("vp_cur_m", i))
    year(45, fx(fx_obj, "vp_cur"))
    growth(45)
    flow(46, lambda i, m: f"{m}45/$AC$45*{vp_total}")
    year(46, ref(VP, "I40"))
    growth(46)
    put(ws, "D51", 107.9, "D51", "0.0")
    fml(ws, "E51", "=F46", "E51", "0.0")
    growth(51, diff=True)
    for c in TM + TC[1:]:
        ws[f"{c}51"].value = None
    avg(52, lambda i, m: f"{m}90")
    year(52, fx(fx_obj, "hc"))
    growth(52)
    cells(53, "ROUND({c}46/{c}52,1)")
    year(53, "=ROUND(D46/D52,1)")
    growth(53)
    flow(54, lambda i, m: a.m("output_m", i))
    year(54, fx(fx_obj, "output"))
    growth(54)
    # revenue, cost, profit
    flow(55, rev)
    year(55, fx(fx_obj, "rev"))
    growth(55)
    flow(56, lambda i, m: f"{m}55-{tax(i, m)}")
    year(56, f"={fx(fx_obj, 'rev')}-{fx(fx_obj, 'taxes')}")
    growth(56)
    cells(57, "ROUND({c}55/{c}90,1)")
    year(57, fx(fx_obj, "rev_emp"))
    growth(57)
    flow(60, cost)
    year(60, fx(fx_obj, "cost"))
    growth(60)
    # material costs, value added
    cells(61, "{c}84+{c}62")
    year(61, fx(fx_obj, "mat"))
    growth(61)
    flow(62, lambda i, m: a.m("other_m", i))
    year(62, fx(fx_obj, "other"))
    growth(62)
    cells(63, "{c}54-{c}61")
    year(63, fx(fx_obj, "va"))
    growth(63)
    cells(64, "ROUND({c}63/{c}90,1)")
    year(64, "=ROUND(D63/D90,1)")
    growth(64)
    # profit and the bridge to net profit
    cells(65, "{c}56-{c}60")
    year(65, fx(fx_obj, "profit"))
    growth(65)
    flow(66, bridge("subsidy"))
    year(66, fx_obj.br("subsidy", 3))
    growth(66)
    flow(67, bridge("smeta"))
    year(67, fx_obj.br("smeta", 3))
    growth(67)
    cells(68, "{c}65+{c}66-{c}67")
    year(68, "=D65+D66-D67")
    growth(68)
    flow(69, bridge("inv_inc"))
    year(69, fx_obj.br("inv_inc", 3))
    growth(69)
    for c in TM + TC[1:] + ["E"]:
        put(ws, f"{c}70", 0, f"{c}69", "0.0")
    put(ws, "D70", 0, "D69", "0.0")
    put(ws, "F70", "х", "F69")
    flow(71, bridge("inv_exp"))
    year(71, fx_obj.br("inv_exp", 3))
    growth(71)
    flow(72, bridge("lease_sub"))
    year(72, fx_obj.br("lease_sub", 3))
    growth(72)
    flow(73, bridge("interest"))
    year(73, fx_obj.br("interest", 3))
    growth(73)
    flow(74, bridge("lease_pay"))
    year(74, fx_obj.br("lease_pay", 3))
    growth(74)
    cells(75, "{c}69+{c}70-{c}71+{c}72-{c}73-{c}74")
    year(75, "=D69+D70-D71+D72-D73-D74")
    growth(75)
    cells(76, "{c}68+{c}75")
    year(76, fx(fx_obj, "net"))
    growth(76)
    cells(77, "ROUND({c}65/{c}60*100,1)")
    year(77, "=ROUND(D65/D60*100,1)")
    growth(77, diff=True)
    cells(78, "ROUND({c}65/{c}55*100,1)")
    year(78, "=ROUND(D65/D55*100,1)")
    growth(78, diff=True)
    # production costs
    cells(79, "SUM({c}80:{c}84)")
    year(79, "=SUM(D80:D84)")
    growth(79)
    flow(80, lambda i, m: a.m("depr_m", i))
    year(80, fx(fx_obj, "depr"))
    growth(80)
    cells(81, "{c}95+{c}97")
    year(81, "=D95+D97")
    growth(81)
    flow(82, lambda i, m: a.m("contrib_m2", i))
    year(82, f"=ROUND(D81*{a.a('contrib_rate')},1)")
    growth(82)
    cells(83, "{c}62")
    year(83, "=D62")
    growth(83)
    flow(84, lambda i, m: a.m("mat_m", i))
    year(84, f"={fx(fx_obj, 'mat')}-{fx(fx_obj, 'other')}")
    growth(84)
    # headcount, wages, payroll
    avg(90, lambda i, m: a.m("hc", i))
    year(90, fx(fx_obj, "hc"))
    growth(90)
    for i, m in enumerate(TM):
        fml(ws, f"{m}91", a.m("wage", i), "G91", "#,##0.0")
        if i:
            fml(ws, f"{TC[i]}91", f"=ROUND({TC[i]}95/{TC[i]}90/{i + 1}*1000,1)", "G91", "#,##0.0")
    fml(ws, "E91", "=AC91", "E91", "#,##0.0")
    year(91, fx(fx_obj, "wage"), "#,##0.0")
    growth(91)
    flow(95, lambda i, m: f"{m}91*{m}90/1000")
    year(95, fx(fx_obj, "pay_list"))
    growth(95)
    cells(96, "{c}95-{c}97")
    year(96, "=D95-D97")
    flow(97, lambda i, m: a.m("contract_m", i))
    year(97, fx_obj.mcum("contract", 11))
    put(ws, "Y98", "х", "W98")
    stock(99, lambda i, m: a.m("payables_m", i))
    put(ws, "D99", DEBTS_2026["payables"], "D99", "#,##0")
    growth(99)
    stock(103, lambda i, m: a.m("receivables_m", i))
    put(ws, "D103", DEBTS_2026["receivables"], "D103", "#,##0")
    growth(103)
    flow(106, lambda i, m: a.m("invest_m", i))
    put(ws, "D106", INVEST_2026, "D106", "0.0")
    growth(106)
    cells(107, "{c}108+{c}109")
    year(107, "=D108+D109")
    growth(107)
    flow(108, lambda i, m: f"{a.a('help_total')}/12")
    put(ws, "D108", HELP_2026, "D108", "0.0")
    growth(108)
    for c in TM + TC[1:] + ["E"]:
        put(ws, f"{c}109", 0, f"{c}108", "0.0")
    put(ws, "D109", 0, "D108", "0.0")
    put(ws, "F109", "х", "F108")
    sign_block(ws, 118, line_col="F", label_col="B")
    ws.print_area = f"{q(T13)}!$A$1:$AC$121"
    return ws
