"""Forms ПРИБЫЛЬ 54 (profit), ТРУД 37 (labour) and ПЛАН ПО ЗП (monthly payroll)."""
from copy import copy

from .common import ASM, MONTHS_RU, col_shift, q, ref, sign_block
from .core import M75, PLAN77, REV75, clear_block, fml, growth_column, put

P54, T37, PZP = "ПРИБЫЛЬ 54", "ТРУД 37", "ПЛАН ПО ЗП"
DEPR_2026 = 3791.0          # the depreciation of the plan of 2026
WORKERS_SHARE = (118, 164)  # plan 2026: workers / headcount
AUP_2026 = 33               # plan 2026: АУП headcount
SOCIAL_RATE = "1.31"        # payroll fund with social contributions (as in the source form)
BLOCK_LABELS = {1: ("Среднесписочная численность", "чел."), 2: ("Среднемесячная заработная плата", "руб."),
                3: ("Фонд заработной платы ", "тыс.руб."), 4: ("в т.ч. договорники и внешние ", "тыс.руб."),
                5: ("Фонд заработной платы с отчислениями", "тыс.руб."), 6: ("Выручка с НДС", "тыс.руб."),
                7: ("Удельный вес ФЗП в выручке", "%"), 8: ("Соотношение темпов роста выручки и заработной платы", None),
                10: ("рост фонда ЗП,%", None), 11: ("рост заработной платы, %", None), 12: ("рост выручки, %", None),
                14: ("рост производительности, %", None)}
HC, WAGE, FUND, CON, FC, REV, SHARE = range(1, 8)


def _asm_cum(a, key: str, i: int) -> str:
    """Assumptions bridge item (quarterly columns C..F), cumulative through quarter i."""
    if i == 3:
        return ref(ASM, f"G{a.row[key]}")
    return f"SUM({q(ASM)}!$C${a.row[key]}:${'CDEF'[i]}${a.row[key]})"


# ----------------------------------------------------------------------------------------------
def build_54(wb, a, fx_obj):
    from .sources import fx, fxq
    ws = wb[P54]
    clear_block(ws, 6, "I", 34, "AA")  # helper scratch to the right of the table
    ws.column_dimensions["I"].hidden = False
    ws["D4"], ws["E4"] = "2026 год (оценка)", "2027 год (план)"
    ws["C28"] = "Чистый доход (чистая прибыль + амортизация)"
    bridge_rows = {13: "smeta", 14: "subsidy", 16: "inv_exp", 17: "inv_inc", 18: "lease_sub", 19: "lease_pay", 20: "interest"}

    def lines(col: str, year_round: bool):
        fml(ws, f"{col}8", f"={col}6-{col}7", f"{col}8", "0.0")
        fml(ws, f"{col}11", f"={col}8-{col}9", f"{col}11", "0.0")
        fml(ws, f"{col}12", f"={col}11-{col}13+{col}14", f"{col}12", "0.0")
        fml(ws, f"{col}15", f"={col}17+{col}18-{col}16-{col}19-{col}20", f"{col}15", "0.0")
        for r in (21, 22, 23, 24):
            put(ws, f"{col}{r}", 0, f"{col}{r}", "0.0")
        fml(ws, f"{col}25", f"=ROUND({col}12+{col}15,0)" if year_round else f"={col}12+{col}15", f"{col}25", "0.0")
        fml(ws, f"{col}30", f"=ROUND({col}11/{col}9*100,1)", f"{col}30", "0.0")
        fml(ws, f"{col}31", f"=ROUND({col}11/{col}6*100,1)", f"{col}31", "0.0")
        fml(ws, f"{col}32", f"=ROUND({col}25/{col}9*100,1)", f"{col}32", "0.0")

    # ---- 2027 plan: F/G/H = cumulative Q1 / H1 / 9M, E = year
    src = {"E": {"rev": "C33", "tax": "C40", "cost": "C35", "acc": None},
           "F": {"rev": "E33", "tax": "E40", "cost": "E35", "acc": "E45"},
           "G": {"rev": "L34", "tax": "L41", "cost": "L36", "acc": "E45+I45"},
           "H": {"rev": "P34", "tax": "P41", "cost": "P36", "acc": "E45+I45+M45"}}
    for i, col in enumerate(("F", "G", "H", "E")):
        fml(ws, f"{col}6", f"={ref(PLAN77, src[col]['rev'])}", f"{col}6", "0.0")
        fml(ws, f"{col}7", f"={ref(PLAN77, src[col]['tax'])}", f"{col}7", "0.0")
        fml(ws, f"{col}9", f"={ref(PLAN77, src[col]['cost'])}", f"{col}9", "0.0")
        acc = a.a("acc26") if col == "E" else f"{q(PLAN77)}!{src[col]['acc']}"
        fml(ws, f"{col}10", f"={acc}", f"{col}10", "0.0")
        for r, key in bridge_rows.items():
            fml(ws, f"{col}{r}", f"={_asm_cum(a, key, i)}", f"{col}{r}", "0.0")
        lines(col, year_round=(col == "E"))
    fml(ws, "E28", f"=E25+{a.a('depr')}", "E25", "0.0")

    # ---- 2026 estimate: D = year (F/G/H hold the 2027 quarters)
    for i, col in ((3, "D"),):
        fml(ws, f"{col}6", f"={fxq(fx_obj, 'rev', i)}", f"{col}6", "0.0")
        fml(ws, f"{col}7", f"={fx_obj.mcum('taxes', 3 * i + 2)}", f"{col}7", "0.0")
        fml(ws, f"{col}9", f"={fxq(fx_obj, 'cost', i)}", f"{col}9", "0.0")
        fml(ws, f"{col}10", f"={fx(fx_obj, 'acc26')}*{i + 1}/4", f"{col}10", "0.0")
        for r, key in bridge_rows.items():
            fml(ws, f"{col}{r}", f"={fx_obj.br(key, i)}", f"{col}{r}", "0.0")
        lines(col, year_round=(col == "D"))
    fml(ws, "D28", f"=D25+{DEPR_2026}", "E25", "0.0")
    # signatures: УП level approvers kept, branch signatories per the technical spec
    ws["C38"], ws["F38"] = 'Директор филиала "Бубны"', "А.В.Дюрдь"
    ws["C39"], ws["F39"] = "Ведущий экономист", "А.С.Подберезский"
    for addr, tpl in (("C39", "C37"), ("F39", "F37")):
        ws[addr]._style = copy(ws[tpl]._style)
    # growth of 2027 to 2026 (column I): rates of rows 30–32 as the difference in percentage points
    growth_column(ws, "I", [r for r in range(6, 33) if r != 29], "D", "E", "I4", "E4", "2027 к 2026, %", diff_rows=(30, 31, 32), span=2)
    ws.print_area = f"{q(P54)}!$B$1:$I$39"
    return ws


# ----------------------------------------------------------------------------------------------
def _payroll_block(ws, r0: int, hc, fund, contract, revenue, label_year) -> dict:
    """One yearly block: r0 = year/month header row; rows r0+1..r0+7 = HC, wage, fund, contractors, fund+contributions, revenue, share.

    Layout of the sheet: month columns C,D,F,H,...,X and a cumulative column right after each month from February on
    (E = 2 months, G = 3, ..., Y = 12). hc/fund/contract/revenue: function (month index) -> reference (without '=')
    written into the month columns; cumulative columns are averages / sums / derived wage.
    """
    MC = ["C", "D", "F", "H", "J", "L", "N", "P", "R", "T", "V", "X"]
    CC = [None, "E", "G", "I", "K", "M", "O", "Q", "S", "U", "W", "Y"]
    ws[f"A{r0}"] = label_year
    for i in range(12):
        c = MC[i]
        ws[f"{c}{r0}"] = MONTHS_RU[i]
        for off, fn in ((HC, hc), (FUND, fund), (CON, contract), (REV, revenue)):
            ws[f"{c}{r0 + off}"] = "=" + fn(i)
        if CC[i]:
            k = CC[i]
            cells = lambda off: ",".join(f"{m}{r0 + off}" for m in MC[:i + 1])
            ws[f"{k}{r0}"] = i + 1
            ws[f"{k}{r0 + HC}"] = f"=AVERAGE({cells(HC)})"
            for off in (FUND, CON, REV):
                ws[f"{k}{r0 + off}"] = f"=SUM({cells(off)})"
    for c in MC + [x for x in CC if x]:
        n = 1 if c in MC else CC.index(c) + 1  # cumulative columns: wage per month = fund / headcount / months
        ws[f"{c}{r0 + WAGE}"] = f"=ROUND(({c}{r0 + FUND}-{c}{r0 + CON})/{c}{r0 + HC}/{n}*1000,1)"
        ws[f"{c}{r0 + FC}"] = f"={c}{r0 + FUND}*{SOCIAL_RATE}"
        ws[f"{c}{r0 + SHARE}"] = f"={c}{r0 + FC}*100/{c}{r0 + REV}"
    for off, (txt, unit) in BLOCK_LABELS.items():
        if off <= SHARE:
            ws[f"A{r0 + off}"], ws[f"B{r0 + off}"] = txt, unit
    return {"hc": r0 + HC, "wage": r0 + WAGE, "fund": r0 + FUND, "contract": r0 + CON, "rev": r0 + REV}


PZP_26, PZP_27 = 3, 13  # header rows (the year and the months) of the blocks of 2026 / 2027 of ПЛАН ПО ЗП; a title stands a row above
PZP_LOOK = (32, 48)  # rows of the source file holding the block of 2026: the title, the header and the 15 rows below (their look)


def build_plan_zp(wb, a, fx_obj):
    """«ПЛАН ПО ЗП»: two blocks only — the estimate of 2026 and the plan of 2027 with the growth lines to it. The blocks of 2023 and
    2025 of the source are removed; the block of 2026 moves to the top of the sheet keeping its look, the block of 2027 is a copy."""
    ws = wb[PZP]
    first, last = PZP_LOOK
    look = [[copy(ws.cell(row=r, column=c)._style) for c in range(1, 27)] for r in range(first, last)]
    heights = [ws.row_dimensions[r].height for r in range(first, last)]
    blank = copy(ws.cell(row=100, column=1)._style)
    for mr in list(ws.merged_cells.ranges):
        ws.unmerge_cells(str(mr))
    for r in range(1, 80):  # the sheet starts from a clean page: no values, no borders, no heights of the removed blocks
        for c in range(1, 29):
            cell = ws.cell(row=r, column=c)
            cell.value, cell._style = None, copy(blank)
        ws.row_dimensions[r].height = None
        ws.row_dimensions[r].hidden = False
    titles = ((PZP_26, 'Показатели среднемесячной заработной платы по филиалу "Бубны" в 2026 году (оценка)'),
              (PZP_27, 'Показатели среднемесячной заработной платы по филиалу "Бубны" в 2027 году (план), '
                       'соотношение темпов роста выручки и заработной платы'))
    for r0, title in titles:
        for dr in range(-1, last - first - 1):  # −1 .. 14: the title row, the header and the rows below the block
            for ci in range(1, 27):
                ws.cell(row=r0 + dr, column=ci)._style = copy(look[dr + 1][ci - 1])
            ws.row_dimensions[r0 + dr].height = heights[dr + 1]
        ws.merge_cells(f"A{r0 - 1}:Y{r0 - 1}")
        ws[f"A{r0 - 1}"] = title
    # 2026 estimate: months of the facts sheet (fund = total fund including contractors)
    rows26 = _payroll_block(ws, PZP_26, lambda i: fx_obj.m("hc", i), lambda i: fx_obj.m("fund", i),
                            lambda i: fx_obj.m("contract", i), lambda i: fx_obj.m("rev", i), 2026)
    # 2027 plan: months of the assumptions sheet, revenue from 7.5
    r0 = PZP_27
    rows27 = _payroll_block(ws, r0, lambda i: a.m("hc", i), lambda i: a.m("fund_all_m", i),
                            lambda i: a.m("contract_m", i), lambda i: f"={ref(REV75, f'{M75[i]}29')}", 2027)
    for off in (8, 10, 11, 12, 14):
        ws.merge_cells(f"A{r0 + off}:B{r0 + off}")
        ws[f"A{r0 + off}"] = BLOCK_LABELS[off][0]
    p_hc, p_wage, p_fund, p_rev = rows26["hc"], rows26["wage"], rows26["fund"], rows26["rev"]
    cols = [col_shift("C", i) for i in range(23)]  # the months and the cumulative columns C..Y, as in the block of 2026
    for i, c in enumerate(cols):
        ws[f"{c}{r0 + 8}"] = f"=(({c}{rows27['rev']}/{c}{rows27['hc']})/({c}{p_rev}/{c}{p_hc}))/({c}{rows27['wage']}/{c}{p_wage})"
        ws[f"{c}{r0 + 10}"] = f"={c}{rows27['fund']}/{c}{p_fund}*100"
        ws[f"{c}{r0 + 11}"] = f"=ROUND(({c}{rows27['wage']}/{c}{p_wage}*100),1)"
        ws[f"{c}{r0 + 12}"] = f"={c}{rows27['rev']}/{c}{p_rev}*100"
        ws[f"{c}{r0 + 14}"] = f"=ROUND((({c}{rows27['rev']}/{c}{rows27['hc']})/({c}{p_rev}/{c}{p_hc})*100),1)"
    end = sign_block(ws, r0 + 17, line_col="C")
    ws.print_area = f"{q(PZP)}!$A${PZP_26 - 1}:$Y${end + 1}"
    return {"y2026": rows26, "y2027": rows27}


# ----------------------------------------------------------------------------------------------
def build_37(wb, a, fx_obj, zp_rows):
    ws = wb[T37]
    ws.sheet_state = "visible"
    clear_block(ws, 7, "D", 15, "N")
    clear_block(ws, 24, "D", 29, "N")  # D..H table, J..N old helper scratch
    ws["D5"], ws["E5"], ws["D6"], ws["E6"] = "2026г.", "2027г.", "(оценка)", "(план)"
    w, hc_plan = WORKERS_SHARE
    # column -> (cumulative column of the payroll block, months); D = 2026 estimate, E/F/G/H = 2027 plan
    layouts = ((zp_rows["y2027"], {"E": ("Y", 12), "F": ("G", 3), "G": ("M", 6), "H": ("S", 9)}),
               (zp_rows["y2026"], {"D": ("Y", 12)}))
    for rows, cols in layouts:
        for col, (zc, n) in cols.items():
            fml(ws, f"{col}7", f"={ref(PZP, f'{zc}{rows['hc']}')}", f"{col}7", "0.0")
            fml(ws, f"{col}24", f"={ref(PZP, f'{zc}{rows['fund']}')}", f"{col}24", "0.0")
            fml(ws, f"{col}26", f"={ref(PZP, f'{zc}{rows['contract']}')}", f"{col}26", "0.0")
            fml(ws, f"{col}8", f"={col}7", f"{col}8", "0.0")
            fml(ws, f"{col}9", f"=ROUND({col}7*{w}/{hc_plan},0)", f"{col}9", "0.0")
            fml(ws, f"{col}10", f"={col}8-{col}9", f"{col}10", "0.0")
            put(ws, f"{col}11", 13, f"{col}11", "0.0")
            fml(ws, f"{col}12", f"={col}10-{col}11", f"{col}12", "0.0")
            fml(ws, f"{col}14", f"=ROUND({AUP_2026:g}*{col}7/{hc_plan},0)", f"{col}14", "0.0")
            fml(ws, f"{col}15", f"={col}14/{col}7*100", f"{col}15", "0.0")
            fml(ws, f"{col}25", f"={col}24-{col}26", f"{col}25", "0.0")
            fml(ws, f"{col}27", f"=({col}24-{col}26)/{n}/{col}7*1000", f"{col}27", "0.0")
            fml(ws, f"{col}28", f"={col}27", f"{col}28", "0.0")
    for col in "DEFGH":  # tariff rate of the 1st category: level of the corrected plan 2026 (115 from Q3)
        put(ws, f"{col}30", 115, f"{col}30", "0")
    growth_column(ws, "I", (*range(7, 16), *range(24, 29), 30), "D", "E", "I5", "E5", "2027 к 2026, %", diff_rows=(15,), span=2)
    ws["B35"], ws["D35"] = "Ведущий экономист", "А.С.Подберезский"
    ws.print_area = f"{q(T37)}!$B$2:$I$35"
    return ws
