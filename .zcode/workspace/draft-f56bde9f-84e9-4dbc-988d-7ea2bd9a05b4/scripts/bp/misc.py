"""Costs by elements (51), value added (52), depreciation (53), taxes (55), machinery and repair (47–49), monthly payroll (Зар плата).

The totals by economic elements of 51–53 are the figures of ТАБЛИЦА 13 (the 2026 estimate of the technical spec grown by the
indices of К_ДОПУЩЕНИЯ 2027); the breakdown of the material costs by kind is the sum of the technological cards (МТЗ 12, МТЗ 24).
The two sources do not tie: the difference is shown as the line 1.1.1 "not disclosed by the technological cards". Feeds of own
production are at the cost of the crop production in МТЗ 24: in 51 they are shown for reference, so that they are not counted twice."""
from openpyxl.styles import Alignment, Font
from openpyxl.utils import column_index_from_string, get_column_letter

from .cash import (CASH_26, CASH_M, MCOLS, NUM, P_GROUP, P_M0, PURCH, QCOLS, REPAIR, TOP, ZAK, ZAK_Q, Monthly, _layout, _title,
                   quarter_even)
from .common import BORDER, HEAD_FILL, MONTHS_SHORT, TOTAL_FILL, q, ref, sign_block
from .core import M75, M77, PLAN77, REV75, fml, put
from .crops import FEED, MTZ12, MTZ24
from .sources import fx, fxq

F51, F52, F53, F55 = "51 (затрт)", "52 (ДС)", "53 (амортиз)", "55 (налоги)"
F47, F48, F49, ZP, TRUD, DBST = "табл 47 техн", "48 (оборуд)", "49 (рем техн)", "Зар плата", "ТРУД 37", "ДБ-ст"
T13, P54, HERD = "ТАБЛИЦА 13", "ПРИБЫЛЬ 54", "ПОГОЛОВЬЕ 16"
X = "х"
# header of the monthly layout where rates are met: their change is given in percentage points
TOP_PP = ("2026 г. (оценка)", "2027 г. (план)", "2027 к 2026, % (доля, рентабельность — п.п.)") + TOP[3:]
END = {"F": "I", "J": "M", "N": "Q", "R": "U", "V": "M", "W": "Q", "X": "U"}  # the last month of the cumulative columns

# "year" layout: 2026 | 2027 | growth | Q1 | H1 | 9M | year 2027 (the periods are cumulative); positions of the data columns
YEAR_COLS = (("2026 г. (оценка)", 14, NUM), ("2027 г. (план)", 14, NUM), ("2027 к 2026, %", 11, "0.0"),
             ("январь–март", 13, NUM), ("январь–июнь", 13, NUM), ("январь–сентябрь", 13, NUM), ("январь–декабрь 2027", 14, NUM))
Y26, Y27, GROW, YQ1, YH1, Y9M, YYEAR = range(7)
PLAN = (Y27, YQ1, YH1, Y9M, YYEAR)  # the plan columns without the growth
T13_COL = {Y26: "D", Y27: "E", YQ1: "K", YH1: "Q", Y9M: "W", YYEAR: "AC"}  # the same periods in ТАБЛИЦА 13 (I квартал, I полугодие, 9 месяцев)
MONTH_COLS = [get_column_letter(P_M0 + i) for i in range(12)]  # month columns of the purchases helper
UNIT = ("тыс. руб.", X)  # unit, VAT rate of the two-column lead


def t13(row, col):
    return ref(T13, f"{col}{row}")


def growth(t, i_plan, i_base):
    """Growth of the data column i_plan to i_base (a callable resolved with the row number by Table.fill)."""
    a, b = t.col(i_base), t.col(i_plan)
    return lambda r: f'=IF(OR(N({a}{r})=0,N({b}{r})=0),"{X}",ROUND({b}{r}/{a}{r}*100,1))'


def sum_cols(t, rows, minus=(), y26=None):
    """Year layout of the sum of the rows `rows` minus `minus` (same column). The growth column is the growth of the sum;
    y26 — the 2026 value (a formula / 'х'; by default the same sum)."""
    same = lambda i: "=" + "+".join(f"{t.col(i)}{x}" for x in rows) + "".join(f"-{t.col(i)}{x}" for x in minus)
    return [same(Y26) if y26 is None else y26] + [growth(t, Y27, Y26) if i == GROW else same(i) for i in range(1, 7)]


def t13_vals(t, row):
    """Year layout of a ТАБЛИЦА 13 row."""
    return [f"={t13(row, T13_COL[i])}" if i != GROW else growth(t, Y27, Y26) for i in range(7)]


def scaled(t, cells, share=None):
    """Year layout of the sum cells(column) of МТЗ 12 / МТЗ 24 (plan only: the 2026 estimate by kind is absent), optionally × share."""
    v = lambda col: f"=ROUND({cells(col)}" + (f"*{share}" if share else "") + ",1)"
    return [X, v("J"), growth(t, Y27, Y26), v("N"), v("Q"), v("T"), v("J")]


def mtz_vals(t, *pairs):
    """Year layout of the sum of the rows of МТЗ 12 / МТЗ 24: pairs (sheet, row)."""
    return scaled(t, lambda col: "+".join(ref(sh, f"{col}{r}") for sh, r in pairs))


def feed_shares():
    """(purchased, own) shares of the feed cost of the feed sheet (own feeds — at the cost of the crop production)."""
    f = q(FEED)
    own = f"(SUM({f}!E38:E40)+SUM({f}!E42:E45))"  # hay, haylage, grain haylage, silage, straw, green feeds, milk of the "total" block
    return f"({f}!E46-{own})/{f}!E46", f"{own}/{f}!E46"


def _numeric(v):
    return isinstance(v, (int, float)) or (isinstance(v, str) and v.startswith("="))


def per_head(hc, total_row, cum_row):
    """Cumulative value of the period per one employee: the amount of the period / the average headcount of the period
    (only the month columns are summed: the quarter ones stand between them)."""
    def f(c):
        months = MCOLS[:MCOLS.index(END.get(c, c)) + 1]
        amount = f"{c}{cum_row}" if c in END else "SUM(" + ",".join(f"{m}{total_row}" for m in months) + ")"
        return f"=ROUND({amount}/AVERAGE({','.join(f'{m}{hc}' for m in months)}),1)"
    return f


def bridge_cols(a, key):
    """Formulas of a quarterly series of К_ДОПУЩЕНИЯ 2027 (the bridge of ПРИБЫЛЬ 54) for every column of the monthly layout:
    the months are even inside the quarter, the cumulative columns are the sums of the quarters."""
    def f(c):
        if c in QCOLS:
            return a.q(key, QCOLS.index(c))
        if c in ("V", "W", "X"):
            return "(" + "+".join(a.q(key, j) for j in range(("V", "W", "X").index(c) + 2)) + ")"
        return quarter_even(a, key, MCOLS.index(c))
    return f


class Table:
    """Styled form on a fresh sheet: A — number, B — label, the `lead` columns (unit, base, rate), then the data columns."""

    def __init__(self, wb, title, cols, lead=(("Ед. изм.", 11, None),), label_width=68):
        idx = wb.index(wb[title])
        del wb[title]
        ws = wb.create_sheet(title, idx)
        ws.sheet_view.showGridLines = False
        self.ws, self.r, self.cols, self.lead, self.k = ws, 4, cols, lead, len(lead)
        self.n = 3 + self.k + len(cols)  # last column index
        self.width = label_width
        ws.column_dimensions["A"].width = 7
        ws.column_dimensions["B"].width = label_width
        for i, (_, width, _) in enumerate(lead):
            ws.column_dimensions[get_column_letter(3 + i)].width = width
        for i, (_, width, _) in enumerate(cols):
            ws.column_dimensions[self.col(i)].width = width

    def col(self, i):
        return get_column_letter(3 + self.k + i)

    def title(self, text, note):
        ws = self.ws
        ws["A1"] = text
        ws["A1"].font = Font(name="Times New Roman", size=14, bold=True)
        ws["A2"] = note
        ws["A2"].font = Font(name="Times New Roman", size=9, italic=True)
        heads = ["№ п/п", "Наименование показателей"] + [h for h, _, _ in self.lead] + [h for h, _, _ in self.cols]
        for i, text in enumerate(heads, 1):
            c = ws.cell(4, i, text)
            c.fill, c.border = HEAD_FILL, BORDER
            c.font = Font(name="Times New Roman", size=10, bold=True)
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.row_dimensions[4].height = 46

    def subheader(self, cells):
        """Second header row for a block with its own meaning of the columns: cells = [((column, span), text), ...]."""
        r = self.r + 1
        self.r = r
        for i in range(1, self.n + 1):
            c = self.ws.cell(r, i)
            c.fill, c.border = HEAD_FILL, BORDER
        for (col, span), text in cells:
            c = self.ws[f"{col}{r}"]
            c.value = text
            c.font = Font(name="Times New Roman", size=10, bold=True)
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            if span > 1:
                self.ws.merge_cells(start_row=r, start_column=column_index_from_string(col), end_row=r,
                                    end_column=column_index_from_string(col) + span - 1)
        self.ws.row_dimensions[r].height = 34

    def _cell(self, r, i, v, bold, total, fmt):
        v = v(r) if callable(v) else v
        c = self.ws.cell(r, i, v)
        if _numeric(v):
            c.number_format = fmt or "#,##0.0"
        c.font = Font(name="Times New Roman", size=11, bold=bold)
        c.border = BORDER
        c.alignment = Alignment(horizontal="right" if _numeric(v) else "center", vertical="center", wrap_text=True)
        if total:
            c.fill = TOTAL_FILL
        return c

    def fill(self, r, values, bold=False, total=False, fmt=None):
        """Data cells of the row: a formula / number / text, None, or a callable(row) returning a formula; fmt overrides the column format."""
        for i, v in enumerate(values):
            self._cell(r, 3 + self.k + i, v, bold, total, fmt or self.cols[i][2])

    def labels(self, r, num, label, lead, bold=False, total=False, indent=1):
        for col, text, align in (("A", num, "center"), ("B", " " * indent * 3 + label, "left")):
            c = self.ws[f"{col}{r}"]
            c.value = text
            c.font = Font(name="Times New Roman", size=11, bold=bold)
            c.border = BORDER
            c.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)
            if total:
                c.fill = TOTAL_FILL
        lead = lead if isinstance(lead, (tuple, list)) else (lead,) * self.k
        for i, v in enumerate(lead):
            self._cell(r, 3 + i, v, bold, total, self.lead[i][2])
        if len(str(label)) > self.width:  # the label wraps: give the row a second line
            self.ws.row_dimensions[r].height = 15 * (1 + len(str(label)) // int(self.width))

    def section(self, text):
        r = self.r + 1
        self.r = r
        for i in range(1, self.n + 1):
            self.ws.cell(r, i).fill, self.ws.cell(r, i).border = HEAD_FILL, BORDER
        self.ws.cell(r, 2, text).font = Font(name="Times New Roman", size=12, bold=True)
        return r

    def row(self, num, label, lead, values, bold=False, total=False, indent=1, fmt=None):
        """Next row; returns its number. Inside the values a formula may use self.r — it is already the number of this row."""
        r = self.r + 1
        self.r = r
        self.labels(r, num, label, lead, bold, total, indent)
        self.fill(r, values, bold, total, fmt)
        return r

    def reserve(self, num=1):
        """Numbers of the next `num` rows, skipped for now (a total above its components)."""
        first = self.r + 1
        self.r += num
        return first

    def note(self, text):
        ws, r = self.ws, self.r + 1
        self.r = r
        c = ws.cell(r, 2, text)
        c.font = Font(name="Times New Roman", size=9, italic=True)
        c.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=self.n)
        ws.row_dimensions[r].height = 13 * (1 + len(text) // 170)

    def finish(self, roles=("director", "economist"), line_col="F"):
        ws = self.ws
        ws.print_area = f"{q(ws.title)}!$A$1:${get_column_letter(self.n)}${self.r + 5}"
        ws.page_setup.orientation = "landscape"
        ws.page_setup.fitToWidth = 1
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        sign_block(ws, self.r + 1, roles=roles, label_col="B", line_col=line_col)


def build_51(wb):
    """51: costs by economic elements — totals of ТАБЛИЦА 13, the material costs by kind from the technological cards."""
    t = Table(wb, F51, YEAR_COLS)
    t.title("ЗАТРАТЫ НА ПРОИЗВОДСТВО (РЕАЛИЗАЦИЮ) ПРОДУКЦИИ на 2027 год",
            "тыс. руб. Итоги по элементам — ТАБЛИЦА 13 (оценка 2026 г. с индексами К_ДОПУЩЕНИЯ 2027); материальные затраты по видам — "
            "технологические карты (МТЗ 12, МТЗ 24, без НДС). Источники между собой не сходятся: разница показана строкой 1.1.1.")
    unit = UNIT[0]
    t.section("Затраты на производство")
    total = t.row("1", "Затраты на производство (реализацию) продукции", unit, t13_vals(t, 79), bold=True, total=True)
    mz = t.row("1.1", "Материальные затраты, всего", unit, t13_vals(t, 84), bold=True)
    rest = t.reserve()  # 1.1.1 — the remainder up to the total of ТАБЛИЦА 13
    buy, own = feed_shares()
    feeds = t.row("", "в т.ч. корма покупные (комбикорм, меласса, соль, мел)", unit, scaled(t, lambda c: ref(MTZ24, f"{c}8"), buy), indent=2)
    meds = t.row("", "в т.ч. медикаменты и ветпрепараты", unit, mtz_vals(t, (MTZ24, 9)), indent=2)
    fert = t.row("", "в т.ч. удобрения", unit, mtz_vals(t, (MTZ12, 8)), indent=2)
    prot = t.row("", "в т.ч. средства защиты растений", unit, mtz_vals(t, (MTZ12, 9)), indent=2)
    seeds = t.row("", "в т.ч. семена и посадочный материал", unit, mtz_vals(t, (MTZ12, 10)), indent=2)
    k2 = t.row("1.1.2", "покупные комплектующие изделия и полуфабрикаты", unit, sum_cols(t, [feeds, meds, fert, prot, seeds], y26=X), bold=True)
    own_feed = t.row("", "справочно: корма собственной выработки по себестоимости (их материальные затраты учтены по видам в строках 1.1.2–1.1.6 "
                          "растениеводства, в итог не входят)", unit, scaled(t, lambda c: ref(MTZ24, f"{c}8"), own), indent=2)
    gas = t.row("", "в т.ч. газ природный", unit, mtz_vals(t, (MTZ12, 12), (MTZ24, 11)), indent=2)
    el = t.row("", "в т.ч. электрическая энергия", unit, mtz_vals(t, (MTZ12, 13), (MTZ24, 12)), indent=2)
    k3 = t.row("1.1.3", "топливно-энергетические ресурсы", unit, sum_cols(t, [gas, el], y26=X), bold=True)
    k4 = t.row("1.1.4", "ГСМ (нефтепродукты)", unit, mtz_vals(t, (MTZ12, 15), (MTZ24, 14)), bold=True)
    k5 = t.row("1.1.5", "работы и услуги производственного характера, выполненные сторонними организациями", unit,
               mtz_vals(t, (MTZ12, 20), (MTZ24, 19)), bold=True)
    k6 = t.row("1.1.6", "прочие материальные затраты", unit, mtz_vals(t, (MTZ12, 21), (MTZ24, 20)), bold=True)
    kinds = [k2, k3, k4, k5, k6]
    t.labels(rest, "1.1.1", "сырьё и материалы — материальные затраты, не раскрытые в технологических картах (остаток до итога ТАБЛИЦА 13: "
                            "прочие подразделения, общепроизводственные и общехозяйственные материальные затраты)", unit)
    t.fill(rest, sum_cols(t, [mz], minus=kinds, y26=X))
    t.row("1.2", "Затраты на оплату труда", unit, t13_vals(t, 81), bold=True)
    t.row("1.3", "Отчисления на социальные нужды", unit, t13_vals(t, 82), bold=True)
    t.row("1.4", "Амортизация основных средств и нематериальных активов", unit, t13_vals(t, 80), bold=True)
    other = t.row("1.5", "Прочие затраты — всего", unit, t13_vals(t, 83), bold=True)
    t.row("1.5.1", "начисленные налоги, сборы (пошлины), платежи в бюджет", unit, [X] * 7, indent=2)
    t.row("1.5.2", "арендная плата (с учетом лизинговых платежей)", unit, [X] * 7, indent=2)
    t.row("1.5.3", "другие затраты (счет 26: расходы по смете потребления)", unit, sum_cols(t, [other], y26=X), indent=2)
    t.section("Справочно")
    var = t.row("2.1", "условно-переменные издержки (материальные и прочие затраты)", unit, sum_cols(t, [mz, other]), bold=True)
    fixed = t.row("2.2", "условно-постоянные издержки (оплата труда, отчисления, амортизация)", unit, sum_cols(t, [total], minus=[mz, other]), bold=True)
    rev = {Y26: ref(P54, "D8"), Y27: ref(P54, "E8"), YQ1: ref(P54, "F8"), YH1: ref(P54, "G8"), Y9M: ref(P54, "H8"), YYEAR: ref(P54, "E8")}
    for num, label, src in (("2.3", "материалоёмкость продукции (материальные затраты на 1 руб. выручки без налогов), коп.", mz),
                            ("2.4", "затраты на 1 рубль выручки без налогов, коп.", total)):
        t.row(num, label, "коп.", [f"=ROUND({t.col(i)}{src}/{rev[i]}*100,1)" if i != GROW else growth(t, Y27, Y26) for i in range(7)])
    t.note("Примечания: 1) оценка 2026 г. в разрезе видов материальных затрат в исходных данных отсутствует — по видам приведён только план 2027 г.; "
           "2) оплата труда, отчисления и амортизация приняты по ТАБЛИЦА 13 (весь филиал), материальные затраты по видам — по технологическим картам "
           "растениеводства и животноводства; строка 1.1.1 — материальные затраты бухгалтерского учёта, не раскрытые картами; "
           "3) строки 1.5.1 и 1.5.2 заполняются по данным бухгалтерского учёта о налогах, включаемых в затраты.")
    t.finish()
    return {"total": total, "mz": mz, "rest": rest, "kinds": kinds, "feeds": feeds, "own_feed": own_feed, "var": var, "fixed": fixed}


def build_52(wb, fx_obj):
    """52: gross value added of ТАБЛИЦА 13 by cumulative periods against the 2026 estimate."""
    cols = (("январь–март 2027", 12, NUM), ("январь–июнь 2027", 12, NUM), ("январь–сентябрь 2027", 12, NUM),
            ("январь–декабрь 2027 (план)", 14, NUM), ("январь–март 2026", 12, NUM), ("январь–июнь 2026", 12, NUM),
            ("январь–сентябрь 2026", 12, NUM), ("январь–декабрь 2026 (оценка)", 14, NUM), ("2027 к 2026, %", 11, "0.0"))
    t = Table(wb, F52, cols, lead=(("Номер строки", 9, "0"), ("Номер строки по форме 4-ф", 11, "0")), label_width=76)
    t.title("РАСЧЕТ ВАЛОВОЙ ДОБАВЛЕННОЙ СТОИМОСТИ на 2027 год",
            "тыс. руб. Показатели плана — ТАБЛИЦА 13 (стр. 31, 35–37, 43); оценка 2026 г. по периодам — К_ФАКТ 2026 (техническое задание): "
            "объём производства и материальные затраты по периодам 2026 г. в исходных данных отсутствуют — приведены за год.")
    P26, PYEAR, GRW = 4, 7, 8  # data columns: first of the past year, the past year, growth
    plan = lambda row: [f"={t13(row, c)}" for c in ("K", "Q", "W", "AC")]
    year_only = lambda row: [X, X, X, f"={t13(row, 'D')}"]
    past = lambda key: [f"={fxq(fx_obj, key, i)}" for i in range(4)]
    t.row("1", "Объём произведенной продукции (работ, услуг) в текущих ценах за вычетом налогов", (1, 1), plan(54) + year_only(54) + [growth(t, 3, PYEAR)])
    t.row("2", "Материальные затраты", (2, 3), plan(61) + year_only(61) + [growth(t, 3, PYEAR)])
    t.row("3", "Из строки 2 плата за природные ресурсы", (3, 203), [X] * 9, indent=2)
    t.row("4", "Из строки 2 отдельные статьи затрат", (4, 215), [X] * 9, indent=2)
    va = t.row("5", "Добавленная стоимость (строка 1 − строка 2)", (5, X),
               plan(63) + [f"={fxq(fx_obj, 'va_emp', i)}*{fxq(fx_obj, 'hc', i)}" for i in range(3)] + [f"={fx(fx_obj, 'va')}"] + [growth(t, 3, PYEAR)],
               bold=True)
    hc = t.row("6", "Среднесписочная численность", (6, X), plan(90) + past("hc") + [growth(t, 3, PYEAR)], fmt="0.0")
    va_emp = t.row("7", "Добавленная стоимость на одного работающего", (7, X), plan(64) + past("va_emp") + [growth(t, 3, PYEAR)], bold=True)
    k = (3, 6, 9, 12) * 2
    t.row("8", "Производительность труда по валовой добавленной стоимости (в среднем за месяц)", (8, X),
          [f"=ROUND({t.col(i)}{va_emp}/{k[i]},1)" for i in range(GRW)] + [growth(t, 3, PYEAR)])
    t.note("Примечание: добавленная стоимость 2026 г. за периоды — добавленная стоимость на одного работающего × среднесписочная численность "
           "оценки 2026 г.; в графе «2027 к 2026» — отношение за год.")
    t.finish(line_col="F")
    return {"va": va, "hc": hc, "va_emp": va_emp}


def build_53(wb, a, cash_rows):
    """53: composition and depreciation of the fixed assets (only the depreciation of the plan and the investments are available)."""
    t = Table(wb, F53, YEAR_COLS)
    t.title("СОСТАВ И АМОРТИЗАЦИЯ ОСНОВНЫХ СРЕДСТВ на 2027 год",
            "тыс. руб. Амортизация — ТАБЛИЦА 13 (стр. 42.1); ТЗ п. 4.4: план амортизации 3 791–4 995 тыс. руб., принято 3 800.")
    unit, none = UNIT[0], [X] * 7
    t.section("Основные средства")
    t.row("1", "Первоначальная (восстановительная) стоимость основных средств на конец года", unit, none)
    t.row("", "в том числе машин и оборудования", unit, none, indent=2)
    t.row("2", "Стоимость амортизируемого имущества", unit, none)
    t.row("", "в том числе машин и оборудования", unit, none, indent=2)
    dep = t.row("3", "Амортизационные отчисления за период (год)", unit, t13_vals(t, 80), bold=True, total=True)
    t.row("", "в том числе машин и оборудования", unit, none, indent=2)
    t.row("4", "Накопленные амортизационные отчисления на конец периода (года)", unit, none)
    t.row("", "в том числе машин и оборудования", unit, none, indent=2)
    t.row("5", "Остаточная стоимость на конец периода (года)", unit, none)
    t.row("", "в том числе машин и оборудования", unit, none, indent=2)
    t.section("Источники финансирования инвестиций в основной капитал 2027 года (лист «инвест» формы сх)")

    def inv_vals(key, y26):
        return [y26, f"={a.a(key)}", growth(t, Y27, Y26), X, X, X, f"={a.a(key)}"]

    inv26 = "=" + ref(CASH_M, f"C{cash_rows['invest']}")  # 2026: the reference line of the monthly cash budget
    inv = t.row("6", "Инвестиции в основной капитал с НДС", unit, inv_vals("invest_total", inv26), bold=True, total=True)
    own = t.row("", "в том числе за счёт собственных средств (амортизация, прибыль)", unit, inv_vals("invest_own", X), indent=2)
    t.row("", "за счёт средств УП «МИНГАЗ» и прочих источников", unit,
          [X, f"={t.col(Y27)}{inv}-{t.col(Y27)}{own}", growth(t, Y27, Y26), X, X, X, f"={t.col(YYEAR)}{inv}-{t.col(YYEAR)}{own}"], indent=2)
    t.note("Примечание: наличие и износ основных средств на 01.01.2027 в исходных документах отсутствуют — строки 1, 2, 4, 5 заполняются "
           "по данным бухгалтерского учёта (остатки и обороты по счетам 01, 02, 03).")
    t.finish()
    return {"dep": dep, "inv": inv}


def build_55(wb, a, purch):
    """55: taxes — VAT of the revenue and the profit tax of ПРИБЫЛЬ 54, social contributions of ТАБЛИЦА 13, input VAT by estimate."""
    t = Table(wb, F55, YEAR_COLS, lead=(("Налогооблагаемая база, тыс. руб.", 13, NUM), ("Ставка, %", 8, "0.0")), label_width=72)
    t.title("НАЛОГИ, СБОРЫ И ПЛАТЕЖИ на 2027 год",
            "тыс. руб. НДС начисленный и налог на прибыль — ПРИБЫЛЬ 54; отчисления в ФСЗН — ТАБЛИЦА 13; НДС к вычету — оценка "
            "(1/6 сумм с НДС по ставке 20 %: план закупок текущей деятельности и инвестиции), уточняется по данным бухгалтерского учёта. "
            "Ставка — установленная либо эффективная (налог / база).")
    none, lead = [X] * 7, (X, X)
    p54 = lambda row: [f"={ref(P54, f'D{row}')}", f"={ref(P54, f'E{row}')}", growth(t, Y27, Y26)] + [f"={ref(P54, f'{c}{row}')}" for c in ("F", "G", "H", "E")]
    rate = lambda r: f'=IF(N(C{r})=0,"{X}",ROUND({t.col(Y27)}{r}/C{r}*100,1))'
    all_, inv = purch["rows"]["all"], purch["rows"]["eng_inv"]
    p = lambda col, row: ref(PURCH, f"{col}{row}")
    ops = lambda c1, c2: f"(SUM({p(c1, all_)}:{c2}{all_})-SUM({p(c1, inv)}:{c2}{inv}))"  # the current activity rows of the budget
    mat = lambda months: f"=ROUND(SUM({ops(MONTH_COLS[0], MONTH_COLS[months - 1])})/6,1)"
    cap = lambda months: "=ROUND((" + "+".join(a.m("invest_m", i) for i in range(months)) + ")/6,1)"
    t.section("Уплачиваемые из выручки от реализации")
    r11 = t.reserve()  # 1.1 — above its components
    out = t.row("1.1.1", "НДС начисленный", (f"={ref(P54, 'E6')}", rate), p54(7))
    r112 = t.reserve()
    m = t.row("1.1.2.1", "в т.ч. по приобретённым материальным ресурсам (оценка)", (f"=ROUND(({p('G', all_)}-{p('G', inv)})/1000,1)", rate),
              [X, mat(12), growth(t, Y27, Y26), mat(3), mat(6), mat(9), mat(12)], indent=2)
    t.row("1.1.2.2", "по приобретённым прочим товарно-материальным ценностям", lead, none, indent=2)
    c = t.row("1.1.2.3", "по приобретённым (ввезённым) основным средствам (оценка)", (f"={a.a('invest_total')}", rate),
              [X, cap(12), growth(t, Y27, Y26), cap(3), cap(6), cap(9), cap(12)], indent=2)
    t.labels(r112, "1.1.2", "НДС к вычету", lead, bold=True)
    t.fill(r112, sum_cols(t, [m, c], y26=X), bold=True)
    t.labels(r11, "1.1", "НДС, подлежащий уплате (возврату)", lead, bold=True, total=True)
    t.fill(r11, sum_cols(t, [out], minus=[r112], y26=X), bold=True, total=True)
    t.row("1.2", "единый налог для производителей сельскохозяйственной продукции", lead, none)
    t.row("1.3", "акцизы", lead, none)
    t.row("1.4", "прочие", lead, none)
    r15 = t.row("1.5", "Итого налогов, сборов, платежей, уплачиваемых из выручки", lead, sum_cols(t, [r11], y26=X), bold=True)
    t.section("Уплачиваемые из прибыли (доходов)")
    prof = t.row("2.1", "налог на прибыль", (f"={ref(P54, 'E12')}+{ref(P54, 'E15')}", rate), p54(21))
    t.row("2.2", "налог на доходы", lead, none)
    t.row("2.3", "целевые сборы, уплачиваемые в местный бюджет", lead, none)
    t.row("2.4", "прочие", lead, none)
    r25 = t.row("2.5", "Итого налогов, сборов, платежей, уплачиваемых из прибыли", lead, sum_cols(t, [prof]), bold=True)
    t.section("Относимые на себестоимость")
    t.row("3.1", "платежи за землю", lead, none)
    t.row("3.2", "налог за использование природных ресурсов (экологический)", lead, none)
    t.row("3.3", "налог на недвижимость", lead, none)
    soc = t.row("3.4", "отчисления в Фонд социальной защиты населения", (f"={t13(81, 'E')}", f"=ROUND({a.a('contrib_rate')}*100,0)"), t13_vals(t, 82))
    t.row("3.5", "отчисления по обязательному страхованию", lead, none)
    t.row("3.6", "таможенные сборы и платежи, уплачиваемые при ввозе", lead, none)
    t.row("3.7", "прочие", lead, none)
    r38 = t.row("3.8", "Итого налогов, сборов, платежей, относимых на себестоимость", lead, sum_cols(t, [soc]), bold=True)
    total = t.row("4", "Всего налогов, сборов и платежей (стр. 1.5 + стр. 2.5 + стр. 3.8)", lead, sum_cols(t, [r15, r25, r38], y26=X), bold=True, total=True)
    t.note("Примечание: НДС к вычету по приобретённым товарно-материальным ценностям и основным средствам (строки 1.1.2.1 и 1.1.2.3) определён "
           "расчётно — 1/6 стоимости приобретённых ресурсов (ставка 20 %), уточняется по данным бухгалтерского учёта. Налог на прибыль и его "
           "база — по ПРИБЫЛЬ 54 (прибыль до налогообложения); прочие налоги — исходные данные не предоставлены.")
    t.finish(line_col="H")
    return {"vat": r11, "accrued": out, "credit": r112, "materials": m, "capex": c, "profit": prof, "soc": soc, "total": total}


FLEET_47 = (("Нагрузка на единицу техники: сельскохозяйственных угодий, фактическая, га", 12, NUM),
            ("сельскохозяйственных угодий, требуемая*, га", 12, NUM),
            ("посевов (посадки) сельскохозяйственных культур, фактическая, га", 12, NUM), ("посевов (посадки), требуемая*, га", 12, NUM),
            ("Недостаёт техники для проведения полевых работ, ед.", 12, "0"), ("", 10, None), ("", 30, None))
FLEET_48 = (("Приходится на 100 голов соответствующих животных: фактически", 13, "0.000"),
            ("технологически обоснованное значение*", 13, "0.000"), ("Недостаёт техники и оборудования, ед.", 12, "0"),
            ("", 10, None), ("", 12, None), ("", 10, None), ("", 30, None))
ACQ_HEAD = ((("A", 1), "№"), (("B", 1), "Приобретение техники и оборудования в 2027 году"), (("C", 1), "Количество, ед."),
            (("D", 2), "Цена с НДС, тыс. руб."), (("F", 2), "Сумма с НДС, тыс. руб."), (("H", 2), "Срок приобретения"),
            (("J", 1), "Источник финансирования"))


def _acquisition(t, purch):
    """Block of the machinery and equipment to acquire: the trailer of the investor sheet and the investment items of the purchases plan."""
    t.subheader(ACQ_HEAD)
    ws = t.ws
    r1 = t.r + 1
    t.row("1", "Прицеп-скотовоз ТПС-6-01", 1, [500, None, f"=ROUND(C{r1}*D{r1},1)", None, "06–12.2027", None,
                                               "лист «инвест» формы сх: прочие источники"], bold=True)
    zak, items = ws.parent[ZAK], [it for it in purch["items"] if it[1] == "eng_inv"]
    months = sorted({i for src, *_ in items for i, col in enumerate(ZAK_Q)
                     if isinstance(zak[f"{col}{src}"].value, (int, float)) and zak[f"{col}{src}"].value})
    period = (f"{MONTHS_SHORT[months[0]]}–{MONTHS_SHORT[months[-1]]}.2027" if len(months) > 1 else f"{MONTHS_SHORT[months[0]]}.2027") if months else "2027 г."
    r2 = t.r + 1
    inv_row = purch["rows"]["eng_inv"]
    t.row("2", f"Инструмент, приборы и электрооборудование — план закупок, инвестиционная деятельность ({len(items)} позиций)", X,
          [X, None, f"=ROUND({ref(PURCH, 'G%d' % inv_row)}/1000,1)", None, period, None, "план закупок"])
    r3 = t.r + 1
    t.row("", "Итого приобретение техники и оборудования", X, [X, None, f"=SUM(F{r1}:F{r2})", None, None, None, None], bold=True, total=True)
    for r in (r1, r2, r3):
        for rng in (f"D{r}:E{r}", f"F{r}:G{r}", f"H{r}:I{r}"):
            ws.merge_cells(rng)
        ws[f"C{r}"].number_format = "0.###"
        ws[f"D{r}"].number_format = ws[f"F{r}"].number_format = NUM
    return r3


def build_47(wb, purch):
    """47: fleet adequacy (the fleet data are absent — the rows are left for the engineering service) and the acquisitions of 2027."""
    t = Table(wb, F47, FLEET_47, lead=(("Наличие техники на 01.01.2027, ед.", 12, "0"),), label_width=62)
    t.title("РАСЧЕТ ОСНАЩЕННОСТИ ОСНОВНЫМИ ВИДАМИ СЕЛЬСКОХОЗЯЙСТВЕННОЙ ТЕХНИКИ на 2027 год (табл. 47)",
            "Наличие техники на 01.01.2027, нагрузка на единицу и недостающее количество в исходных данных отсутствуют — блок заполняется "
            "главной инженерной службой; приобретение техники — по листу «инвест» формы сх и плану закупок (тыс. руб. с НДС).")
    t.section("Оснащённость техникой")
    blank = [None] * 7
    t.row("1", "Тракторы", "", blank)
    t.row("", "Комбайны:", "", blank)
    for num, name in (("2", "зерноуборочные"), ("3", "кормоуборочные"), ("4", "картофелеуборочные"), ("5", "льноуборочные"), ("6", "свеклоуборочные")):
        t.row(num, name, "", blank, indent=2)
    for num, name in (("7", "Плуги"), ("8", "Комбинированные почвообрабатывающе-посевные агрегаты"), ("9", "Сеялки для кукурузы и свеклы"),
                      ("10", "Косилки"), ("11", "Опрыскиватели"), ("12", "Разбрасыватели минеральных удобрений"),
                      ("13", "Машины для внесения твердых органических удобрений"), ("14", "Прицепы-скотовозы")):
        t.row(num, name, "", blank)
    total = _acquisition(t, purch)
    t.note("Примечание: * требуемая нагрузка определяется исходя из технологически обоснованных нормативов и объёмов работ; "
           "недостаёт = площадь / требуемую нагрузку − наличие. Прицеп-скотовоз ТПС-6-01 (500 тыс. руб. с НДС) — по листу «инвест» формы сх.")
    t.finish(line_col="F")
    return {"total": total}


def build_48(wb, purch):
    """48: equipment of the livestock farms (the availability data are absent) and the acquisitions of 2027."""
    t = Table(wb, F48, FLEET_48, lead=(("Наличие на 01.01.2027, ед.", 12, "0"),), label_width=62)
    t.title("РАСЧЕТ ОСНАЩЕННОСТИ ОСНОВНЫМИ МАШИНАМИ И ОБОРУДОВАНИЕМ ДЛЯ ЖИВОТНОВОДСТВА на 2027 год (табл. 48)",
            "Наличие оборудования на 01.01.2027 и технологически обоснованные значения в исходных данных отсутствуют — блок заполняется "
            "главной инженерной службой и главным зоотехником; поголовье на конец 2027 г. — ПОГОЛОВЬЕ 16; приобретение — тыс. руб. с НДС.")
    t.section("Молочно-товарные фермы и комплексы")
    blank = [None] * 7
    for num, name in (("1", "Кормораздатчики-смесители"), ("2", "Доильные установки"), ("3", "Установки для охлаждения молока"),
                      ("4", "Самоходные погрузчики"), ("5", "Оборудование для удаления навоза из помещений"), ("6", "Прицепы-скотовозы")):
        t.row(num, name, "", blank)
    total = _acquisition(t, purch)
    t.section("Справочно")
    herd = t.row("7", "Поголовье КРС на конец 2027 г., всего", "гол.", [None] * 7)
    cows = t.row("", "в том числе коровы", "гол.", [None] * 7, indent=2)
    per = t.row("8", "Приходится прицепов-скотовозов на 100 голов КРС на конец 2027 г. (с учётом приобретения)", "ед.", [None] * 7)
    for addr, formula, fmt_ in ((f"C{herd}", f"={ref(HERD, 'D25')}", "#,##0.##"), (f"C{cows}", f"={ref(HERD, 'N25')}", "#,##0"),
                                (f"D{per}", f"=ROUND(C{total - 2}*100/C{herd},3)", "0.000")):
        c = t.ws[addr]
        c.value, c.number_format = formula, fmt_
        c.alignment = Alignment(horizontal="right", vertical="center")
    t.note("Примечание: * технологически обоснованное значение — по нормам оснащения молочно-товарных ферм; недостаёт = поголовье × обоснованное "
           "значение / 100 − наличие.")
    t.finish(line_col="F")
    return {"total": total, "per_head": per}


def build_49(wb, purch):
    """49: repair and maintenance costs by kind of machinery from the purchases plan (sums with VAT)."""
    t = Table(wb, F49, YEAR_COLS, lead=(("Ед. изм.", 9, None), ("Ставка НДС, %", 9, "0")), label_width=84)
    t.title("РАСЧЕТ ЗАТРАТ НА ТЕХНИЧЕСКОЕ ОБСЛУЖИВАНИЕ И РЕМОНТ ТЕХНИКИ НА 2027 ГОД (табл. 49)",
            "тыс. руб. с НДС, суммы платежей по плану закупок 2027; по периодам — пропорционально количеству месяцев плана. Запчасти для тракторов, "
            "комбайнов и автомобилей и услуги сторонних организаций по ремонту в плане закупок отдельно не выделены (строки 3–13, 18).")
    unit, none = UNIT, [X] * 7
    rng = lambda col: ref(PURCH, f"{col}${purch['first']}:{col}${purch['last']}")

    def item_vals(h):  # a helper row: the yearly cost in rubles, the months in thousand rubles
        months = lambda k: f"SUM({ref(PURCH, f'{MONTH_COLS[0]}{h}:{MONTH_COLS[k - 1]}{h}')})"
        return [X, f"=ROUND({ref(PURCH, f'G{h}')}/1000,1)", growth(t, Y27, Y26), f"=ROUND({months(3)},1)", f"=ROUND({months(6)},1)",
                f"=ROUND({months(9)},1)", f"=ROUND({months(12)},1)"]

    def group_vals(group):  # the helper rows of the group (column U)
        s = lambda cols: "+".join(f'SUMIFS({rng(c)},{rng(P_GROUP)},"{group}")' for c in cols)
        return [X, f"=ROUND({s(['G'])}/1000,1)", growth(t, Y27, Y26), f"=ROUND({s(MONTH_COLS[:3])},1)", f"=ROUND({s(MONTH_COLS[:6])},1)",
                f"=ROUND({s(MONTH_COLS[:9])},1)", f"=ROUND({s(MONTH_COLS)},1)"]

    base = ref(CASH_26, "D63")  # 2026: "запчасти и ремонтные материалы" of the last year's budget
    t.section("Затраты на ремонт и техническое обслуживание по видам техники")
    r1 = t.reserve()
    t.row("2", "в том числе:", unit, none)
    t.row("3", "тракторы", unit, none, indent=2)
    t.row("4", "комбайны:", unit, [None] * 7, indent=2)
    t.row("5", "зерноуборочные", unit, none, indent=3)
    t.row("6", "кормоуборочные", unit, none, indent=3)
    t.row("10", "другие сельскохозяйственные машины для растениеводства", unit, none, indent=2)
    t.row("11", "зерноочистительно-сушильные комплексы, линии", unit, none, indent=2)
    t.row("13", "доильные установки и охладители молока", unit, none, indent=2)
    h = next(purch["first"] + n for n, it in enumerate(purch["items"]) if it[1] == "zoo" and str(it[3]).strip() == "Запасные части и ТО")
    r14 = t.row("14", "другие машины и оборудование для животноводства: запасные части и ТО оборудования животноводческих помещений "
                      "(зоотехническая служба)", unit, item_vals(h), indent=2)
    r15 = t.row("15", "запасные части, материалы и инструмент для ремонта оборудования и инженерных сетей (инженерно-техническая служба; "
                      "группы номенклатуры плана — в скрытом листе К_ЗАКУПКИ 2027)", unit, group_vals(REPAIR), indent=2)
    t.labels(r1, "1", "Всего затрат на ремонт и техническое обслуживание", UNIT, bold=True, total=True)
    t.fill(r1, sum_cols(t, [r14, r15], y26=f"={base}"), bold=True, total=True)
    t.section("Из всех затрат на ремонт и техническое обслуживание")
    t.row("17", "стоимость запасных частей и ремонтных материалов", UNIT, sum_cols(t, [r14, r15], y26=f"={base}"))
    t.row("18", "услуги сторонних организаций", unit, none)
    t.row("", "справочно: без НДС (относится на себестоимость)", UNIT,
          [f"=ROUND({base}*100/120,1)"] + [f"=ROUND({t.col(i)}{r1}*100/120,1)" if i != GROW else growth(t, Y27, Y26) for i in range(1, 7)], indent=2)
    t.note("Примечание: оценка 2026 г. — строка «запчасти и ремонтные материалы» бюджета 2026 г.; текущий ремонт зданий и сооружений "
           "(строительные материалы) и спецодежда в затраты на ремонт техники не включены.")
    t.finish(line_col="H")
    return {"total": r1, "livestock": r14, "engineering": r15}


def build_zp(wb, a):
    """«Зар плата»: monthly plan of labour and payroll of 2027 with the productivity figures."""
    ws = _layout(wb, ZP, 76)
    _title(ws, "План по труду и заработной плате филиала «Бубны» на 2027 год (помесячно)",
           "тыс. руб.; численность — чел., заработная плата — руб. Графа «2026 г.» — оценка за год (ТАБЛИЦА 13, ТРУД 37). Показатели на одного "
           "работающего — нарастающим итогом: сумма периода / среднесписочная численность периода.", TOP_PP, label="Показатель")
    m = Monthly(ws)
    am = lambda key: (lambda i: f"={a.m(key, i)}")
    m.head("Численность и фонд оплаты труда")
    hc = m.flow("hc", "Среднесписочная численность", "чел.", am("hc"), f"={t13(90, 'D')}", agg="avg")
    fund = m.flow("fund", "Фонд оплаты труда списочного состава", "тыс. руб.", am("fund_m"), f"={ref(TRUD, 'D25')}")
    m.flow("contract", "Договорники и внешние совместители", "тыс. руб.", am("contract_m"), f"={ref(TRUD, 'D26')}", indent=2)
    m.flow("fund_all", "Фонд оплаты труда — всего", "тыс. руб.", am("fund_all_m"), f"={t13(81, 'D')}", bold=True, total=True)
    contrib = m.flow("contrib", "Отчисления на социальные нужды", "тыс. руб.", am("contrib_m2"), f"={t13(82, 'D')}")
    full = m.flow("full", "Фонд оплаты труда с отчислениями на социальные нужды", "тыс. руб.", m.sum_of(("fund_all", "contrib")), None, bold=True, total=True)
    ws[f"C{full}"] = f"=C{m.rows['fund_all']}+C{contrib}"
    k = {"F": 3, "J": 3, "N": 3, "R": 3, "V": 6, "W": 9, "X": 12}
    wage = m.derived("wage", "Среднемесячная заработная плата", "руб.",
                     lambda c: f"=ROUND({c}{fund}*1000/{c}{hc}/{k.get(c, 1)},1)", f"={ref(TRUD, 'D27')}", fmt="#,##0", bold=True, total=True)
    m.head("Эффективность труда")
    rev = m.flow("rev", "Выручка от реализации (с НДС) за месяц", "тыс. руб.", m.ref_row(REV75, 29, M75), f"={ref(REV75, 'F29')}")
    rev_c = m.cum("rev_c", "нарастающим итогом", rev)
    va = m.flow("va", "Валовая добавленная стоимость за месяц", "тыс. руб.", am("va_m"), f"={t13(63, 'D')}")
    va_c = m.cum("va_c", "нарастающим итогом", va)

    rev_emp = m.derived("rev_emp", "Выручка от реализации на одного работающего (нарастающим итогом)", "тыс. руб.", per_head(hc, rev, rev_c),
                        f"={t13(57, 'D')}", fmt="0.0", bold=True)
    va_emp = m.derived("va_emp", "Добавленная стоимость на одного работающего (нарастающим итогом)", "тыс. руб.", per_head(hc, va, va_c),
                       f"={t13(64, 'D')}", fmt="0.0", bold=True)
    m.derived("share", "Удельный вес фонда оплаты труда с отчислениями в выручке", "%",
              lambda c: f"=IF({c}{rev}=0,0,ROUND({c}{full}/{c}{rev}*100,1))", f"=ROUND(C{full}/C{rev}*100,1)", fmt="0.0", diff=True)
    for key, label, num in (("k_rev", "Коэффициент соотношения темпов роста выручки на одного работающего и среднемесячной заработной платы "
                                     "(графа «2027 к 2026», за год)", rev_emp),
                            ("k_va", "Коэффициент соотношения темпов роста добавленной стоимости на одного работающего и среднемесячной "
                                     "заработной платы (графа «2027 к 2026», за год)", va_emp)):
        r = m.r + 1
        m.r = r
        m.rows[key] = r
        m._label(r, label, indent=1)
        m._style(r, True, False)
        for c in ["C", "D"] + MCOLS + QCOLS + ["V", "W", "X"]:
            put(ws, f"{c}{r}", "х")
        fml(ws, f"E{r}", f"=ROUND(E{num}/E{wage},3)", fmt="0.00")
    sign_block(ws, m.r + 1, roles=("director", "economist"), label_col="A", line_col="G")
    ws.print_area = f"{q(ZP)}!$A$1:$X${m.r + 5}"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.freeze_panes = "C5"
    return m.rows


def build_dbst(wb, a, cash_rows):
    """«ДБ-ст»: monthly summary of revenue, cost, profit, labour and costs by elements — the justification of 51–55, ТРУД 37, Зар плата."""
    ws = _layout(wb, DBST, 80)
    _title(ws, "Помесячная сводка выручки, себестоимости, прибыли и затрат на производство на 2027 год",
           "тыс. руб.; численность — чел. Выручка — 7.5, налоги из выручки и себестоимость реализованной продукции — ПЛАН РЕАЛИЗ 7.7, чистая "
           "прибыль — ПРИБЫЛЬ 54, затраты на производство — ТАБЛИЦА 13 (К_ДОПУЩЕНИЯ 2027), платежи за материальные ресурсы — денежный бюджет. "
           "Элементы себестоимости реализованной продукции — по структуре затрат ТАБЛИЦА 13. Графа «2026 г.» — оценка.",
           TOP_PP, label="Показатель")
    m = Monthly(ws)
    unit = "тыс. руб."
    am = lambda key: (lambda i: f"={a.m(key, i)}")
    t13d = lambda row: f"={t13(row, 'D')}"
    p54d = lambda addr: f"={ref(P54, addr)}"
    m.head("Доходы и результат от реализации")
    rev = m.flow("rev", "Выручка от реализации товаров (работ, услуг) с НДС", unit, m.ref_row(REV75, 29, M75), f"={ref(REV75, 'F29')}",
                 bold=True, total=True)
    rev_c = m.cum("rev_c", "нарастающим итогом", rev)
    tax = m.flow("tax", "Налоги и отчисления, исчисляемые из выручки", unit, m.ref_row(PLAN77, 40, M77), p54d("D7"))
    net_rev = m.derived("rev_net", "Выручка от реализации без налогов", unit, lambda c: f"={c}{rev}-{c}{tax}", p54d("D8"), bold=True)
    cost = m.flow("cost", "Себестоимость реализованной продукции", unit, m.ref_row(PLAN77, 35, M77), p54d("D9"), bold=True, total=True)
    share = lambda key: (lambda i: f"=ROUND({MCOLS[i]}{cost}*{a.m(key, i)}/{a.m('cost_m', i)},1)")
    d79, d9 = t13(79, "D"), ref(P54, "D9")
    n = m.r  # the material element is the remainder of the month: the rounded shares of the three elements below always sum up
    m.flow("mz_s", "в т.ч. материальные и прочие затраты (по структуре затрат ТАБЛИЦА 13)", unit,
           lambda i: f"={MCOLS[i]}{cost}-SUM({MCOLS[i]}{n + 1}:{MCOLS[i]}{n + 3})",
           f"=ROUND({d9}*({t13(84, 'D')}+{t13(83, 'D')})/{d79},1)", indent=2)
    m.flow("labor_s", "расходы на оплату труда", unit, share("labor_m"), f"=ROUND({d9}*{t13(81, 'D')}/{d79},1)", indent=2)
    m.flow("soc_s", "отчисления на социальные нужды", unit, share("contrib_m2"), f"=ROUND({d9}*{t13(82, 'D')}/{d79},1)", indent=2)
    m.flow("depr_s", "амортизация", unit, share("depr_m"), f"=ROUND({d9}*{t13(80, 'D')}/{d79},1)", indent=2)
    profit = m.derived("profit", "Прибыль, убыток (−) от реализации", unit, lambda c: f"={c}{net_rev}-{c}{cost}", p54d("D11"), bold=True)
    plus, minus = ("subsidy", "lease_sub", "inv_inc"), ("smeta", "inv_exp", "lease_pay", "interest")
    m.derived("net", "Чистая прибыль, убыток (−), с дотациями, субсидией на лизинг и инвестиционными доходами и расходами", unit,
              lambda c: "=" + "+".join([f"{c}{profit}"] + [bridge_cols(a, k)(c) for k in plus])
              + "".join(f"-{bridge_cols(a, k)(c)}" for k in minus), p54d("D25"), bold=True, total=True)
    m.derived("ros", "Рентабельность реализованной продукции, %", "%",
              lambda c: f"=IF({c}{cost}=0,0,ROUND({c}{profit}/{c}{cost}*100,1))", p54d("D30"), fmt="0.0", diff=True)
    m.derived("ros_sales", "Рентабельность продаж, %", "%",
              lambda c: f"=IF({c}{rev}=0,0,ROUND({c}{profit}/{c}{rev}*100,1))", f"=ROUND({ref(P54, 'D11')}/{ref(P54, 'D6')}*100,1)", fmt="0.0",
              diff=True)  # as ПРИБЫЛЬ 54: the profit against the revenue with VAT
    m.head("Труд")
    hc = m.flow("hc", "Среднесписочная численность", "чел.", am("hc"), t13d(90), agg="avg")
    m.derived("rev_emp", "Выручка от реализации с НДС на одного работающего (нарастающим итогом)", unit, per_head(hc, rev, rev_c), t13d(57), fmt="0.0")
    m.head("Производство и затраты на производство")
    m.flow("vp", "Объём производства продукции (валовая продукция в текущих ценах)", unit, am("vp_cur_m"), t13d(45), bold=True)
    m.flow("mat_all", "Материальные и прочие затраты", unit, am("mat_all_m"), t13d(61))
    va = m.flow("va", "Добавленная стоимость", unit, am("va_m"), t13d(63), bold=True, total=True)
    va_c = m.cum("va_c", "нарастающим итогом", va)
    m.derived("va_emp", "Добавленная стоимость на одного работающего (нарастающим итогом)", unit, per_head(hc, va, va_c), t13d(64), fmt="0.0", bold=True)
    m.flow("cost_all", "Затраты на производство — всего", unit, am("cost_m"), t13d(79), bold=True, total=True)
    m.flow("mz", "в т.ч. материальные затраты", unit, lambda i: f"={a.m('mat_all_m', i)}-{a.m('other_m', i)}", t13d(84), indent=2)
    m.flow("labor", "расходы на оплату труда", unit, am("labor_m"), t13d(81), indent=2)
    m.flow("contrib", "отчисления на социальные нужды", unit, am("contrib_m2"), t13d(82), indent=2)
    m.flow("depr", "амортизация", unit, am("depr_m"), t13d(80), indent=2)
    m.flow("other", "прочие затраты", unit, am("other_m"), t13d(83), indent=2)
    m.head("Платежи за материальные ресурсы (с НДС) — по денежному бюджету")
    for key, label, indent in (("purch", "закупки товарно-материальных ценностей по плану закупок", 1),
                               ("p_zoo", "в т.ч. зоотехническая служба", 2), ("p_vet", "в т.ч. ветеринарная служба", 2),
                               ("p_agro", "в т.ч. агрономическая служба", 2),
                               ("p_eng", "в т.ч. инженерно-техническая служба и прочие подразделения", 2),
                               ("fuel", "топливо (ГСМ)", 1), ("energy", "электроэнергия и природный газ", 1),
                               ("services", "работы и услуги сторонних организаций", 1)):
        src = cash_rows[key]
        m.flow("c_" + key, label, unit, lambda i, src=src: f"={ref(CASH_M, f'{MCOLS[i]}{src}')}", f"={ref(CASH_M, f'C{src}')}", indent=indent)
    sign_block(ws, m.r + 1, roles=("director", "economist"), label_col="A", line_col="G")
    ws.print_area = f"{q(DBST)}!$A$1:$X${m.r + 5}"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.freeze_panes = "C5"
    return m.rows
