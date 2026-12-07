"""Material costs by article in the context of months: the annual «Расшифровка материальных затрат» of the branch (the example of
the customer: 14 articles, the periods from the start of the year) — the plan of 2027 against the estimate of 2026.

2026: January–October — the actual amounts of the example (the differences of its cumulative periods); November–December — the
remainder up to ТАБЛИЦА 13 (стр. 42.5) in the shares of the first quarter. 2027: the estimate of 2026 × the index of the driver of
the article (the gross output of the livestock or of the crops, the energy and the services of the cash budget, form 49, the
headcount, the herd); the remainder up to ТАБЛИЦА 13 is spread over the articles by one coefficient. By months — the structure of
2026 of the article (the write-off of the own feeds in September and the seasonal works are kept). The other elements (sheet 2 of
the example): January–October — the actual amounts, November–December — the remainder up to ТАБЛИЦА 13; when the plan of 2026 is
already exceeded (the amortization) — at the level of October.
"""
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter

from .cash import CASH_M
from .common import ASM, MONTHS_RU, new_sheet, q, ref, sign_block, style_cell
from .core import fml, put
from .misc import F49
from .summary import T13, TM, VP

MZ, ZATR, CALCMZ = "МАТЗАТРАТЫ на производство", "ЗАТРАТЫ НА ПРО-ВО и РЕАЛИЗАЦИЮ", "К_МЗ 2027"
HEAD, GREY = "FFDDEBF7", "FFEDEDED"  # the colours of the header and of the total lines (as in the other forms)
# the columns of the cumulative periods January..October of 2026 in the two sheets of the example (the second one has an extra
# pair «July» of its own before «January–July»)
SRC_COLS = {MZ: ("D", "G", "J", "M", "P", "S", "V", "Y", "AB", "AE"), ZATR: ("D", "G", "J", "M", "P", "S", "Z", "AC", "AF", "AI")}
ARTICLES = ("Корма", "ГСМ", "Газ", "Средства защиты", "Удобрения", "Электроэнергия", "Материалы", "Искусственное осеменение",
            "Работы сторонних организаций", "Запасные части", "Износ спецодежды", "Молоко за вредность", "Подстилка", "Семена")
KEYS = ("mz_feeds", "mz_fuel", "mz_gas", "mz_protection", "mz_fertilizers", "mz_electricity", "mz_materials", "mz_ai",
        "mz_services", "mz_spares", "mz_workwear", "mz_milk_hazard", "mz_bedding", "mz_seeds")
# the other elements of the example: the label, the row of ТАБЛИЦА 13, the key of the justification
ELEMENTS = (("Оплата труда", 81, "labor"), ("Отчисления", 82, "contrib"), ("Амортизация", 80, "mz_depr"),
            ("Страховые взносы", 83, "mz_insurance"), ("Услуги других субъектов хозяйствования", 83, "mz_other_services"),
            ("Суточные и подъемные", 83, "mz_travel"), ("Другие затраты", 83, "mz_other"))
OTHERS = ("mz_insurance", "mz_other_services", "mz_travel", "mz_other")  # «прочие затраты»: one row 83 of ТАБЛИЦА 13 for the four
PERIODS = ("Январь",) + tuple(f"Январь-{MONTHS_RU[i]}" for i in range(1, 12))
FIRST, TOTAL, T13ROW, REST = 6, 20, 21, 22  # the rows of the articles in the calculation sheet
EFIRST = 25  # the first row of the other elements; the row after the last one is their total
NUM, RATE = "#,##0", "0.0"
MONTH_NOTE = ("Январь–октябрь 2026 г. — фактические затраты (файл «АНАЛИЗ МАТЕРИАЛЬНЫХ ЗАТРАТ ЯНВАРЬ - ОКТЯБРЬ 2026 в сравнении "
              "с 2025 годом»); ноябрь–декабрь 2026 г. — остаток до ТАБЛИЦА 13 в долях I квартала; 2027 г. — оценка 2026 г. × "
              "индекс статьи-драйвера × коэффициент приведения к итогу ТАБЛИЦА 13, по месяцам — структура 2026 г.")
L = get_column_letter
CUM26, CUM27 = L(3 + 33), L(4 + 33)  # the columns «Январь-декабрь» of the tables: 2026 and 2027
RATECOL = L(5 + 33)  # … and the growth of January–December


def _norm(text):
    """A label of the example: the case, the extra spaces and the Latin homoglyphs («Искуcственное») do not matter."""
    return " ".join(str(text or "").replace("c", "с").split()).lower()


def read_example(path):
    """The cumulative January..October of 2026 by the article and by the other element: {sheet title: {label: [10 amounts]}}."""
    from openpyxl import load_workbook

    wb = load_workbook(path, data_only=True)
    out = {}
    for title, labels in ((MZ, ARTICLES), (ZATR, tuple(e[0] for e in ELEMENTS))):
        ws, found = wb[title], {}
        for row in ws.iter_rows(min_col=1, max_col=2):
            label = next((x for x in labels if _norm(x) == _norm(row[1].value)), None)
            if label:
                vals = [ws[f"{c}{row[0].row}"].value for c in SRC_COLS[title]]
                if not all(isinstance(v, (int, float)) for v in vals):
                    raise ValueError(f"{title}: the period amounts of «{label}» are not numbers: {vals}")
                found[label] = [float(v) for v in vals]
        missing = [x for x in labels if x not in found]
        if missing:
            raise ValueError(f"{title}: no rows {missing}")
        out[title] = found
    return out


def _write_actual(ws, r, values):
    """The cumulative January..October (typed) and the months January..October (the differences)."""
    for j, v in enumerate(values):
        put(ws, f"{L(3 + j)}{r}", v, f"C{FIRST}", NUM)
    for j in range(10):
        fml(ws, f"{L(13 + j)}{r}", f"={L(3 + j)}{r}-{L(2 + j)}{r}" if j else f"=C{r}", f"M{FIRST}", NUM)


def _articles(ws, example, cash_rows, a):
    k = lambda key: f"={ref(CASH_M, f'X{cash_rows[key]}')}/{ref(CASH_M, f'C{cash_rows[key]}')}"  # the monthly budget: 2027 / 2026
    crops, anim = f"={ref(VP, 'K39')}/{ref(VP, 'I39')}", f"={ref(VP, 'K13')}/{ref(VP, 'I13')}"
    hc, herd = f"={ref(T13, 'E52')}/{ref(T13, 'D52')}", f"={ref(T13, 'E9')}/{ref(T13, 'D9')}"
    same = "На уровне оценки 2026 г."
    # the index of the article in 2027 and its source
    index = (anim, crops, "=1", crops, crops, k("energy"), "=1", "=1", k("services"), f"={ref(F49, 'F6')}/{ref(F49, 'E6')}",
             hc, hc, herd, crops)
    notes = ("валовая продукция животноводства (лист ВП2026)", "валовая продукция растениеводства", same, "валовая продукция растениеводства",
             "валовая продукция растениеводства", "расходы на электроэнергию и газ денежного бюджета (оценка филиала)", same,
             "поголовье коров без изменения", "работы и услуги сторонних организаций денежного бюджета",
             "затраты на ремонт и техническое обслуживание (форма 49)", "численность работников", "численность работников",
             "поголовье скота (ТАБЛИЦА 13, стр. 1)", "валовая продукция растениеводства")
    for i, name in enumerate(ARTICLES):
        r = FIRST + i
        put(ws, f"B{r}", name, f"B{FIRST}")
        _write_actual(ws, r, example[MZ][name])
        share = f"SUM(M{r}:O{r})/SUM($M${TOTAL}:$O${TOTAL})"  # the shares of the first quarter
        for c in ("W", "X"):
            fml(ws, f"{c}{r}", f"=MAX($Y${REST},0)*{share}/2", f"M{FIRST}", NUM)
        fml(ws, f"Y{r}", f"=SUM(M{r}:X{r})", f"M{FIRST}", NUM)
        fml(ws, f"Z{r}", index[i], f"Z{FIRST}", "0.000")
        fml(ws, f"AA{r}", f"=Y{r}*Z{r}", f"AA{FIRST}", NUM)
        # the remainder up to ТАБЛИЦА 13: every article is brought to the total by one coefficient (row REST)
        fml(ws, f"AB{r}", f"=AA{r}*($AB${REST}-1)", f"AB{FIRST}", NUM)
        fml(ws, f"AC{r}", f"=AA{r}+N(AB{r})", f"AC{FIRST}", NUM)
        for j in range(12):
            fml(ws, f"{L(30 + j)}{r}", f"=IF($Y{r}=0,0,$AC{r}*{L(13 + j)}{r}/$Y{r})", f"AD{FIRST}", NUM)
        fml(ws, f"AP{r}", f"=ROUND(SUM(AD{r}:AO{r})-AC{r},2)", f"AP{FIRST}", NUM)
        put(ws, f"AQ{r}", notes[i], f"AQ{FIRST}").alignment = Alignment(horizontal="left", vertical="center")
    for n in list(range(13, 26)) + [27, 28, 29] + list(range(30, 43)):  # M..Y, AA..AC, AD..AP
        fml(ws, f"{L(n)}{TOTAL}", f"=SUM({L(n)}{FIRST}:{L(n)}{TOTAL - 1})", f"{L(n)}{FIRST}", NUM)
    put(ws, f"B{TOTAL}", "ВСЕГО", f"B{FIRST}")
    put(ws, f"B{T13ROW}", "ТАБЛИЦА 13, стр. 42.5 — материальные затраты из затрат на производство", f"B{FIRST}")
    fml(ws, f"Y{T13ROW}", f"={ref(T13, 'D84')}", f"Y{FIRST}", NUM)
    # the plan of 2027 is taken from the assumptions, not from ТАБЛИЦА 13: its months follow this sheet (a circle otherwise)
    fml(ws, f"AC{T13ROW}", f"={a.a('mat_2026')}*{a.a('mat_idx')}-{a.a('other_cost')}", f"AC{FIRST}", NUM)
    put(ws, f"B{REST}", "Остаток на ноябрь–декабрь 2026 г. (ТАБЛИЦА 13 − январь–октябрь) / остаток 2027 г. и коэффициент приведения "
                        "статей к итогу ТАБЛИЦА 13", f"B{FIRST}")
    fml(ws, f"Y{REST}", f"=Y{T13ROW}-SUM(L{FIRST}:L{TOTAL - 1})", f"Y{FIRST}", NUM)  # L is the cumulative January–October
    fml(ws, f"AA{REST}", f"=AC{T13ROW}-AA{TOTAL}", f"AA{FIRST}", NUM)
    fml(ws, f"AB{REST}", f"=IF(AA{TOTAL}=0,0,AC{T13ROW}/AA{TOTAL})", f"AB{FIRST}", "0.0000")
    put(ws, f"B{REST + 1}", "Контроль: итог статей против ТАБЛИЦА 13 (должно быть 0)", f"B{FIRST}")
    fml(ws, f"Y{REST + 1}", f"=ROUND(Y{TOTAL}-Y{T13ROW},2)", f"Y{FIRST}", NUM)
    fml(ws, f"AC{REST + 1}", f"=ROUND(AC{TOTAL}-AC{T13ROW},2)", f"AC{FIRST}", NUM)


def _elements(ws, example):
    last = EFIRST + len(ELEMENTS)  # the total of «прочие»
    for i, (name, t13, key) in enumerate(ELEMENTS):
        _write_actual(ws, EFIRST + i, example[ZATR][name])
    for i, (name, t13, key) in enumerate(ELEMENTS):
        r = EFIRST + i
        put(ws, f"B{r}", name, f"B{FIRST}")
        if i < 3:  # a row of ТАБЛИЦА 13 of its own; when the plan of 2026 is already exceeded — at the level of October
            fml(ws, f"Z{r}", f"={ref(T13, f'D{t13}')}", f"Z{FIRST}", NUM)
            for c in ("W", "X"):
                fml(ws, f"{c}{r}", f"=MAX(Z{r}-L{r},0)/2+IF(Z{r}-L{r}<0,V{r},0)", f"M{FIRST}", NUM)
            fml(ws, f"AA{r}", f"={ref(T13, f'E{t13}')}", f"AA{FIRST}", NUM)
            for j in range(12):
                fml(ws, f"{L(30 + j)}{r}", f"={ref(T13, f'{TM[j]}{t13}')}", f"AD{FIRST}", NUM)
        else:  # «прочие затраты»: one row of ТАБЛИЦА 13 for the four items, in the shares of January–October
            share = f"L{r}/$L${last}"
            for c in ("W", "X"):
                fml(ws, f"{c}{r}", f"=MAX($Z${last}-$L${last},0)*{share}/2", f"M{FIRST}", NUM)
            fml(ws, f"AA{r}", f"=$AA${last}*$Y{r}/$Y${last}", f"AA{FIRST}", NUM)
            for j in range(12):
                fml(ws, f"{L(30 + j)}{r}", f"={ref(T13, f'{TM[j]}83')}*$Y{r}/$Y${last}", f"AD{FIRST}", NUM)
        fml(ws, f"Y{r}", f"=SUM(M{r}:X{r})", f"M{FIRST}", NUM)
        fml(ws, f"AB{r}", f"=IF(Y{r}=0,0,AA{r}/Y{r})", f"AB{FIRST}", "0.000")
        fml(ws, f"AC{r}", f"=AA{r}", f"AC{FIRST}", NUM)
    put(ws, f"B{last}", "Итого прочие", f"B{FIRST}")
    for n in list(range(3, 26)) + [28, 29] + list(range(30, 42)):
        fml(ws, f"{L(n)}{last}", f"=SUM({L(n)}{EFIRST + 3}:{L(n)}{last - 1})", f"{L(n)}{FIRST}", NUM)
    fml(ws, f"Z{last}", f"={ref(T13, 'D83')}", f"Z{FIRST}", NUM)
    fml(ws, f"AA{last}", f"={ref(T13, 'E83')}", f"AA{FIRST}", NUM)
    cost = last + 2
    put(ws, f"B{cost}", "ТАБЛИЦА 13, стр. 42 — затраты на производство", f"B{FIRST}")
    fml(ws, f"Y{cost}", f"={ref(T13, 'D79')}", f"Y{FIRST}", NUM)
    fml(ws, f"AC{cost}", f"={ref(T13, 'E79')}", f"AC{FIRST}", NUM)
    put(ws, f"B{cost + 1}", "Итого затрат (статьи + другие элементы)", f"B{FIRST}")
    for c in ("Y", "AC"):
        fml(ws, f"{c}{cost + 1}", f"={c}{TOTAL}+SUM({c}{EFIRST}:{c}{EFIRST + 2})+{c}{last}", f"{c}{FIRST}", NUM)
    put(ws, f"B{cost + 2}", "Отклонение от ТАБЛИЦА 13, стр. 42 (2026: фактическая амортизация выше плана)", f"B{FIRST}")
    for c in ("Y", "AC"):
        fml(ws, f"{c}{cost + 2}", f"=ROUND({c}{cost + 1}-{c}{cost},2)", f"{c}{FIRST}", NUM)
    return {key: EFIRST + i for i, (_, _, key) in enumerate(ELEMENTS)}, {"cost_t13": cost, "cost": cost + 1, "cost_dev": cost + 2}


class _Table:
    """One of the two annual tables: a row of the sheet for every article / element, 12 periods × (2026, 2027, темп)."""

    def __init__(self, wb, name, title, subtitle):
        self.ws, self.r, self.rows = wb.create_sheet(name), 7, []
        ws = self.ws
        ws.sheet_view.showGridLines = False
        ws.column_dimensions["A"].width, ws.column_dimensions["B"].width = 6, 42
        ws["A1"] = 'Филиал "Бубны"  УП "МИНГАЗ"'
        ws["A2"], ws["A3"] = title, subtitle
        for addr in ("A1", "A2", "A3"):
            ws[addr].font = Font(name="Times New Roman", size=12 if addr != "A3" else 11, bold=addr != "A3", italic=addr == "A3")
            ws[addr].alignment = Alignment(horizontal="left", vertical="center")  # the text runs on over the empty cells
        ws.page_setup.orientation = "landscape"  # the table is wide: one page wide, as many pages tall as needed
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
        for addr, text in (("A5", "№ п/п"), ("B5", "Наименование показателя")):
            put(ws, addr, text)
            style_cell(ws, addr, bold=True, fill=HEAD)
        style_cell(ws, "A6", fill=HEAD)
        style_cell(ws, "B6", fill=HEAD)
        ws.merge_cells("A5:A6")
        ws.merge_cells("B5:B6")
        for i, period in enumerate(PERIODS):
            c26, c27, ct = L(3 + 3 * i), L(4 + 3 * i), L(5 + 3 * i)
            for addr, text in ((f"{c26}5", period), (f"{c26}6", "2026 (оценка)"), (f"{c27}6", "2027 (план)"), (f"{ct}5", "Темп к 2026, %")):
                put(ws, addr, text)
                style_cell(ws, addr, bold=True, fill=HEAD)
            ws.merge_cells(f"{c26}5:{c27}5")
            ws.merge_cells(f"{ct}5:{ct}6")
            for col in (c26, c27, ct):
                ws.column_dimensions[col].width = 10
        ws.row_dimensions[5].height = 42

    def section(self, text):
        put(self.ws, f"A{self.r}", text).font = Font(name="Times New Roman", size=10, bold=True)
        self.r += 1

    def _line(self, num, label, amounts, bold, fill, indent):
        """amounts: for every period the formulas (2026, 2027) or None; the growth is calculated."""
        ws, r = self.ws, self.r
        put(ws, f"A{r}", num)
        put(ws, f"B{r}", ("   " * indent) + label)
        for i in range(12):
            c26, c27, ct = L(3 + 3 * i), L(4 + 3 * i), L(5 + 3 * i)
            for addr, formula in ((f"{c26}{r}", amounts[i][0]), (f"{c27}{r}", amounts[i][1])):
                put(ws, addr, formula)
                style_cell(ws, addr, NUM, bold=bold, fill=fill)
            put(ws, f"{ct}{r}", f'=IF(N({c26}{r})=0,"х",ROUND({c27}{r}/{c26}{r}*100,1))')
            style_cell(ws, f"{ct}{r}", RATE, bold=bold, fill=fill)
        style_cell(ws, f"A{r}", bold=bold, fill=fill)
        style_cell(ws, f"B{r}", bold=bold, fill=fill, align="left")
        self.r += 1
        return r

    def row(self, num, label, calc_row):
        amounts = [(f"={q(CALCMZ)}!M{calc_row}" if i == 0 else f"=SUM({q(CALCMZ)}!M{calc_row}:{L(13 + i)}{calc_row})",
                    f"={q(CALCMZ)}!AD{calc_row}" if i == 0 else f"=SUM({q(CALCMZ)}!AD{calc_row}:{L(30 + i)}{calc_row})") for i in range(12)]
        r = self._line(num, label, amounts, False, None, 1)
        self.rows.append(r)
        return r

    def total(self, label, rows):
        amounts = [("=" + "+".join(f"{L(3 + 3 * i)}{x}" for x in rows), "=" + "+".join(f"{L(4 + 3 * i)}{x}" for x in rows))
                   for i in range(12)]
        return self._line("", label, amounts, True, GREY, 0)

    def control(self, label, calc26, calc27):
        ws, r = self.ws, self.r
        self.r += 1
        put(ws, f"B{r}", label)
        put(ws, f"{CUM26}{r}", f"={q(CALCMZ)}!{calc26}")
        put(ws, f"{CUM27}{r}", f"={q(CALCMZ)}!{calc27}")
        style_cell(ws, f"B{r}", align="left")
        style_cell(ws, f"{CUM26}{r}", NUM)
        style_cell(ws, f"{CUM27}{r}", NUM)
        return r


def build(wb, a, cash_rows, example):
    """The calculation sheet and the two tables; the rows for the justification and its registry. The monthly material costs of
    the assumptions (and through them of ТАБЛИЦА 13 and of the quarterly columns of the forms) follow the articles."""
    new_sheet(wb, CALCMZ, tab_color="FFED7D31", hidden=False)
    ws = wb[CALCMZ]
    ws["A1"] = "МАТЕРИАЛЬНЫЕ ЗАТРАТЫ ПО СТАТЬЯМ В РАЗРЕЗЕ МЕСЯЦЕВ: оценка 2026 года и план 2027 года, тыс. руб."
    ws["A2"] = MONTH_NOTE
    ws["A2"].font = Font(name="Times New Roman", size=9, italic=True)
    heads = (("B", "Статья"), ("C", "2026, накопленным итогом: январь–октябрь (факт)"), ("M", "2026 по месяцам: январь–декабрь"),
             ("Y", "2026 год"), ("Z", "индекс 2027 / 2026"), ("AA", "2027 до приведения"), ("AB", "приведение к ТАБЛИЦА 13"), ("AC", "2027 год"),
             ("AD", "2027 по месяцам: январь–декабрь"), ("AP", "контроль месяцев"), ("AQ", "источник индекса"))
    for col, text in heads:
        put(ws, f"{col}4", text)
        style_cell(ws, f"{col}4", bold=True, fill=HEAD)
    ws.row_dimensions[4].height = 46
    for c1, c2 in (("C", "L"), ("M", "X"), ("AD", "AO")):
        ws.merge_cells(f"{c1}4:{c2}4")
    for i in range(12):
        ws.column_dimensions[L(13 + i)].width = 9
        ws.column_dimensions[L(30 + i)].width = 9
    ws.column_dimensions["AQ"].width = 60
    _articles(ws, example, cash_rows, a)
    put(ws, "B24", "Другие элементы затрат на производство и реализацию (лист «ЗАТРАТЫ НА ПРО-ВО и РЕАЛИЗАЦИЮ» примера)", f"B{FIRST}").font = \
        Font(name="Times New Roman", size=11, bold=True)
    ws["B24"].alignment = Alignment(horizontal="left")
    el_rows, cost_rows = _elements(ws, example)
    asm, row = wb[ASM], a.row["mat_m"]
    for j in range(12):  # the monthly material costs of the assumptions are the sums of the articles
        fml(asm, f"{L(3 + j)}{row}", f"={ref(CALCMZ, f'{L(30 + j)}{TOTAL}')}")
    put(asm, f"B{row}", str(asm[f"B{row}"].value).split(" — ")[0] + " — по статьям листа К_МЗ 2027", f"B{row}")

    mz = _Table(wb, MZ, "Расшифровка материальных затрат на производство", "за 2027 год (план) в сравнении с 2026 годом (оценка), тыс. руб.")
    mz_rows = [mz.row(str(i + 1), name, FIRST + i) for i, name in enumerate(ARTICLES)]
    mz_total = mz.total("ВСЕГО", mz_rows)
    mz.control("ТАБЛИЦА 13, стр. 42.5 — материальные затраты из затрат на производство", f"Y{T13ROW}", f"AC{T13ROW}")
    mz.control("Отклонение итога от ТАБЛИЦА 13 (должно быть 0)", f"Y{REST + 1}", f"AC{REST + 1}")
    sign_block(mz.ws, mz.r, roles=("director", "economist"), label_col="B", line_col="D")

    zt = _Table(wb, ZATR, "Расшифровка затрат на производство и реализацию продукции",
                "за 2027 год (план) в сравнении с 2026 годом (оценка), тыс. руб.")
    zt.section("I. МАТЕРИАЛЬНЫЕ ЗАТРАТЫ НА ПРОИЗВОДСТВО")
    zt_articles = [zt.row(str(i + 1), name, FIRST + i) for i, name in enumerate(ARTICLES)]
    zt_mz = zt.total("ИТОГО", zt_articles)
    zt_elements = {}
    for i, (name, t13, key) in enumerate(ELEMENTS):
        zt.section(("II. ОПЛАТА ТРУДА", "III. ОТЧИСЛЕНИЯ", "IV. АМОРТИЗАЦИЯ", "V. ПРОЧИЕ")[min(i, 3)]) if i <= 3 else None
        zt_elements[key] = zt.row(str(15 + i), name, el_rows[key])
    zt_other = zt.total("ИТОГО прочие", [zt_elements[k] for k in OTHERS])
    zt_total = zt.total("ВСЕГО затрат", [zt_mz, zt_elements["labor"], zt_elements["contrib"], zt_elements["mz_depr"], zt_other])
    zt.control("ТАБЛИЦА 13, стр. 42 — затраты на производство (2026 г. — план; фактическая амортизация выше)",
               f"Y{cost_rows['cost_t13']}", f"AC{cost_rows['cost_t13']}")
    sign_block(zt.ws, zt.r, roles=("director", "economist"), label_col="B", line_col="D")
    return {"calc": CALCMZ, "sheets": (MZ, ZATR), "col": RATECOL, "articles": dict(zip(KEYS, range(FIRST, TOTAL))), "elements": el_rows,
            "mz_rows": mz_rows, "mz_total": mz_total, "zt_articles": zt_articles, "zt_mz": zt_mz, "zt_elements": zt_elements,
            "zt_other": zt_other, "zt_total": zt_total, "rest": REST, "t13": T13ROW, "cost": cost_rows}
