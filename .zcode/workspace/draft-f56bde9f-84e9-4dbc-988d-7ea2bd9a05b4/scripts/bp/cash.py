"""Cash budget of the branch for 2027: purchases helper, monthly balance of incomes and expenses, annual balance by quarters.

Sources (all with VAT): revenue by months — 7.5 (calculator); payroll fund with social contributions and the state support,
lease and credit payments — К_ДОПУЩЕНИЯ 2027 (ПРИБЫЛЬ 54); purchases — the approved ПЛАН ЗАКУПОК 2027 (every item has
quantities by month, the cost is spread over the months proportionally); fuel, energy and services — МТЗ 12 / МТЗ 24.
Investments are shown for reference: by the investor sheet of the perspective plan they are financed by the head office
(УП «МИНГАЗ») and own sources and are not paid from the operating cash of the branch."""
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter

from .common import BORDER, HEAD_FILL, TOTAL_FILL, new_sheet, q, ref, sign_block
from .core import HID75, M75, REV75, fml, put
from .crops import MTZ12, MTZ24

ZAK, ZAK_CMP = "ПЛАН ЗАКУПОК 2027", "ПЛАН ЗАКУПОК 2027 к 2026"
PURCH = "К_ЗАКУПКИ 2027"
CASH_M, CASH_Y, CASH_26 = "баланс доходов и расходов помес", "Баланс", "баланс д и р помес 2026"
T13, P54 = "ТАБЛИЦА 13", "ПРИБЫЛЬ 54"
ZAK_Q = ["O", "T"] + [get_column_letter(26 + 6 * k) for k in range(10)]  # quantity column of each month block of the plan
SERVICES = {  # budget key -> (label, cells of the 2026 plan total in the comparison sheet)
    "zoo": ("зоотехническая служба (корма, добавки, запчасти, инвентарь)", ("B5",)),
    "vet": ("ветеринарная служба (медикаменты)", ("B8",)),
    "agro": ("агрономическая служба (удобрения, средства защиты, семена)", ("B7",)),
    "eng": ("инженерно-техническая служба и прочие подразделения", ("B6", "B9", "B10", "B11", "B13")),
    "canteen": ("столовая", ("B12",)),
}
MARKERS = {"Зоотехническая": "zoo", "Ветеринарная": "vet", "Агрономическая": "agro", "Инженерно-техническая": "eng", "Столовая": "canteen"}
OPERATING = ("zoo", "vet", "agro", "eng", "canteen")
LABEL_INV = "приобретение оборудования (инвестиционная деятельность)"
REPAIR = "ремонт и ТО"  # group of the purchases helper (column U) for form 49
REPAIR_CATEGORIES = {  # categories of the current purchases of the engineering service related to repair and maintenance
    "Метизы", "Оборудование технологическое", "Инструмент", "Инструмент бензо", "Инструмент ручной", "Оснастка", "Оборудование сварочное",
    "Инвентарь для электрогазосварочного и полиэтилена", "Электротехнические материалы и комплектующие", "Кабель, удлинители, муфты соединительные",
    "Коммутационная аппаратура", "Электрооборудование", "Сантехническая арматура и материалы", "Кран", "Прокат (лист, профиль)",
    "Гибкие соединения", "Светильники, лампы, источники света", "Запасные части к котлам", "Запасные части к торфобрикетному прессу",
    "Отделочные материалы",
}
P_KEY, P_M0 = 20, 8  # purchases helper: column of the budget key, first month column
P_GROUP = "U"  # purchases helper: column of the form 49 group
MCOLS = ["G", "H", "I", "K", "L", "M", "O", "P", "Q", "S", "T", "U"]  # months of the cash budget
QCOLS = ["F", "J", "N", "R"]  # quarters
NUM = "#,##0.0"


def read_purchases(wb):
    """Items with a cost of the approved purchases plan: (source row, budget key, category, name, unit)."""
    ws = wb[ZAK]
    items, service, activity, category = [], None, None, None
    for r in range(15, ws.max_row + 1):
        b = ws[f"B{r}"].value
        if isinstance(b, str):
            if b.startswith("Филиал"):
                service = next(v for k, v in MARKERS.items() if k in b)
            elif "деятельност" in b:
                activity = "inv" if b.startswith("Инвест") else "op"
            elif b.strip() == "ИТОГИ":
                category = None
            continue
        if isinstance(b, (int, float)):  # item row: index, name in C, yearly quantity in M, yearly cost in CH
            if isinstance(ws[f"CH{r}"].value, (int, float)):
                key = service if activity != "inv" else f"{service}_inv"
                items.append((r, key, category, ws[f"C{r}"].value, ws[f"I{r}"].value))
            continue
        texts = [v for v in (ws[f"D{r}"].value, ws[f"C{r}"].value) if isinstance(v, str) and v.strip()]
        if texts:  # category header row
            category = texts[0].strip()
    return items


def build_purchases(wb):
    """Hidden helper: one row per item of the purchases plan, the yearly cost spread over the months by the quantities."""
    ws = new_sheet(wb, PURCH)
    ws["B1"] = "Вспомогательный расчёт: план закупок 2027 (жёлтый лист «ПЛАН ЗАКУПОК 2027») — стоимость позиций по месяцам, тыс. руб."
    ws["B1"].font = Font(name="Times New Roman", size=12, bold=True)
    ws["B2"] = ("Стоимость за год переносится из жёлтого листа (руб.) и распределяется по месяцам пропорционально количеству "
                "месяца: цен по месяцам в плане нет.")
    ws["B2"].font = Font(name="Times New Roman", size=10, italic=True)
    head = ["№", "Строка бюджета", "Категория", "Номенклатура", "Ед. изм.", "Кол-во за год", "Стоимость за год, руб."]
    head += [f"стоим., {m}" for m in ("янв", "фев", "мар", "апр", "май", "июн", "июл", "авг", "сен", "окт", "ноя", "дек")] + ["Строка бюджета", "Группа табл. 49"]
    for i, text in enumerate(head, 1):
        c = ws.cell(4, i, text)
        c.font = Font(name="Times New Roman", size=9, bold=True)
        c.fill = HEAD_FILL
        c.border = BORDER
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[4].height = 42
    for col, width in (("B", 30), ("C", 22), ("D", 40), ("E", 10), ("F", 12), ("G", 16), ("T", 13), (P_GROUP, 14)):
        ws.column_dimensions[col].width = width
    for i in range(P_M0, P_M0 + 12):
        ws.column_dimensions[get_column_letter(i)].width = 9.5
    ws.freeze_panes = "A5"
    items = read_purchases(wb)
    z = q(ZAK)
    first = 5
    for n, (src, key, category, name, unit) in enumerate(items):
        r = first + n
        total_qty = "+".join(f"{z}!{c}{src}" for c in ZAK_Q)
        vals = [n + 1, key, category, name, unit, f"={z}!M{src}", f"={z}!CH{src}"]
        vals += [f'=IF(({total_qty})=0,0,ROUND($G{r}*{z}!{c}{src}/({total_qty})/1000,3))' for c in ZAK_Q]
        vals.append(key)
        vals.append(REPAIR if key == "eng" and str(category).strip() in REPAIR_CATEGORIES else "")
        for i, v in enumerate(vals, 1):
            c = ws.cell(r, i, v)
            c.font = Font(name="Times New Roman", size=9)
            c.number_format = "#,##0.###" if i == 6 else ("#,##0.00" if i == 7 else ("0.000" if i > 7 else "General"))
    last = first + len(items) - 1
    tot = last + 3
    ws.cell(tot - 1, 2, "Итого по строкам бюджета (тыс. руб.; текущая деятельность и приобретение оборудования):").font = Font(name="Times New Roman", size=10, bold=True)
    rows = {}
    for n, key in enumerate(OPERATING + ("eng_inv",)):
        r = tot + n
        rows[key] = r
        ws.cell(r, 1, key)
        ws.cell(r, 2, SERVICES[key][0] if key != "eng_inv" else LABEL_INV)
        ws.cell(r, 7, f"=SUMIFS($G${first}:$G${last},${get_column_letter(P_KEY)}${first}:${get_column_letter(P_KEY)}${last},$A{r})")
        ws.cell(r, 7).number_format = "#,##0.00"
        for i in range(12):
            col = get_column_letter(P_M0 + i)
            ws.cell(r, P_M0 + i, f"=SUMIFS({col}${first}:{col}${last},${get_column_letter(P_KEY)}${first}:${get_column_letter(P_KEY)}${last},$A{r})")
            ws.cell(r, P_M0 + i).number_format = NUM
        for i in range(1, P_KEY + 1):
            c = ws.cell(r, i)
            c.font = Font(name="Times New Roman", size=10, bold=True)
            c.fill = TOTAL_FILL
    r = tot + len(rows)
    rows["all"] = r
    ws.cell(r, 2, "всего по плану закупок")
    for i in (7, *range(P_M0, P_M0 + 12)):
        col = get_column_letter(i)
        c = ws.cell(r, i, f"=SUM({col}{tot}:{col}{r - 1})")
        c.number_format = "#,##0.00" if i == 7 else NUM
        c.font = Font(name="Times New Roman", size=10, bold=True)
    r += 2
    h = get_column_letter(P_M0)
    notes = (
        ("Контроль: итог плана закупок по позициям, тыс. руб.", f"=ROUND(G{rows['all']}/1000,1)"),
        ("Итого по листу «ПЛАН ЗАКУПОК 2027 к 2026» (графа «План закупок 2027»), тыс. руб.", f"=ROUND({ref(ZAK_CMP, 'C14')}/1000,1)"),
        ("Отклонение: в сводке не отражены медикаменты ветеринарной службы; закупки столовой в плане без цен, тыс. руб.", f"={h}{r}-{h}{r + 1}"),
    )
    for n, (text, formula) in enumerate(notes):
        ws.cell(r + n, 2, text).font = Font(name="Times New Roman", size=10)
        ws.cell(r + n, P_M0, formula).number_format = NUM
    ws.cell(r + len(notes), 2, f"Позиций плана с оценкой стоимости: {len(items)}.").font = Font(name="Times New Roman", size=10)
    ws.print_area = f"{q(PURCH)}!$A$1:${P_GROUP}${r + len(notes)}"
    return {"first": first, "last": last, "rows": rows, "n_items": len(items), "items": items}


def quarter_even(a, key: str, i: int) -> str:
    """Month i of the quarterly series of the assumptions (C..F = quarters of ПРИБЫЛЬ 54), even inside the quarter."""
    return f"{a.q(key, i // 3)}/3"


def q_share(a, key: str, i: int) -> str:
    """Monthly share of a crop cost: cumulative shares of the assumptions (C = Q1, D = H1, E = 9 months), even inside a quarter."""
    k = i // 3
    hi = a.q(key, k) if k < 3 else "1"
    lo = a.q(key, k - 1) if k > 0 else "0"
    return f"({hi}-{lo})/3"


class Monthly:
    """Writer of the rows of the monthly cash budget (columns C..X of the form «баланс доходов и расходов помес»)."""

    def __init__(self, ws):
        self.ws, self.r, self.rows = ws, 6, {}

    def _label(self, r, label, unit="", bold=False, italic=False, fill=None, indent=0):
        for col, text, align in (("A", " " * indent * 2 + label, "left"), ("B", unit, "center")):
            c = self.ws[f"{col}{r}"]
            c.value = text
            c.font = Font(name="Times New Roman", size=11, bold=bold, italic=italic)
            c.border = BORDER
            c.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)
            if fill:
                c.fill = fill

    def _style(self, r, bold, total, italic=False):
        for i in range(3, 25):
            c = self.ws.cell(r, i)
            c.font = Font(name="Times New Roman", size=11, bold=bold, italic=italic)
            c.border = BORDER
            c.alignment = Alignment(horizontal="right", vertical="center")
            if total:
                c.fill = TOTAL_FILL

    def head(self, text):
        r = self.r
        self.r += 1
        for i in range(1, 25):
            c = self.ws.cell(r, i)
            c.fill = HEAD_FILL
            c.border = BORDER
        self._label(r, text, bold=True, fill=HEAD_FILL)
        self.ws[f"A{r}"].font = Font(name="Times New Roman", size=12, bold=True)
        return r

    def flow(self, key, label, unit, month_fn, y2026, bold=False, total=False, indent=1, agg="sum"):
        """A row of monthly values. month_fn(i) -> formula (with '=') or number of the month i (0..11); y2026 -> formula / value / 'х'.
        agg: how the quarter and cumulative columns are built of the months — "sum", "last" (stock at the month end) or "avg"."""
        ws, r = self.ws, self.r
        self.r += 1
        self.rows[key] = r
        for i, c in enumerate(MCOLS):
            body = month_fn(i)
            (fml if isinstance(body, str) else put)(ws, f"{c}{r}", body, fmt=NUM)
        groups = [MCOLS[3 * qi: 3 * qi + 3] for qi in range(4)] + [MCOLS[:6], MCOLS[:9], MCOLS]
        for c, months in zip(QCOLS + ["V", "W", "X"], groups):
            fml(ws, f"{c}{r}", self._agg(agg, months, r), fmt=NUM)
        (fml if isinstance(y2026, str) and y2026.startswith("=") else put)(ws, f"C{r}", y2026, fmt=NUM)
        fml(ws, f"D{r}", f"=X{r}", fmt=NUM)
        fml(ws, f"E{r}", f'=IF(N(C{r})=0,"х",ROUND(X{r}/C{r}*100,1))', fmt="0.0")
        self._label(r, label, unit, bold=bold, fill=TOTAL_FILL if total else None, indent=indent)
        self._style(r, bold, total)
        return r

    @staticmethod
    def _agg(agg, months, r):
        cells = [f"{c}{r}" for c in months]  # explicit cells: the quarter columns must not get into a range
        if agg == "last":
            return f"={cells[-1]}"
        if agg == "avg":
            return f"=ROUND(AVERAGE({','.join(cells)}),1)"
        return "=" + "+".join(cells)

    def derived(self, key, label, unit, col_fn, y2026, fmt=NUM, bold=False, total=False, indent=1, diff=False):
        """A row computed from other rows: col_fn(column) -> formula for every column (months, quarters and totals); E = growth to 2026
        (a rate with diff=True: the change in percentage points)."""
        ws, r = self.ws, self.r
        self.r += 1
        self.rows[key] = r
        for c in MCOLS + QCOLS + ["V", "W", "X"]:
            fml(ws, f"{c}{r}", col_fn(c), fmt=fmt)
        fml(ws, f"D{r}", f"=X{r}", fmt=fmt)
        (fml if isinstance(y2026, str) and y2026.startswith("=") else put)(ws, f"C{r}", y2026, fmt=fmt)
        if diff:
            fml(ws, f"E{r}", f'=IF(OR(N(C{r})=0,N(X{r})=0),"х",ROUND(X{r}-C{r},1))', fmt="+0.0;-0.0;0.0")
        else:
            fml(ws, f"E{r}", f'=IF(N(C{r})=0,"х",ROUND(X{r}/C{r}*100,1))', fmt="0.0")
        self._label(r, label, unit, bold=bold, fill=TOTAL_FILL if total else None, indent=indent)
        self._style(r, bold, total)
        return r

    def cum(self, key, label, src):
        """Cumulative row (нарастающим итогом) of the flow row `src`: month by month, the quarter columns = the end of the quarter."""
        ws, r = self.ws, self.r
        self.r += 1
        self.rows[key] = r
        for i, c in enumerate(MCOLS):
            fml(ws, f"{c}{r}", f"={c}{src}" if i == 0 else f"={MCOLS[i - 1]}{r}+{c}{src}", fmt=NUM)
        for qc, mc in zip(QCOLS, ("I", "M", "Q", "U")):
            fml(ws, f"{qc}{r}", f"={mc}{r}", fmt=NUM)
        for c, mc in (("V", "M"), ("W", "Q"), ("D", "U"), ("X", "U")):
            fml(ws, f"{c}{r}", f"={mc}{r}", fmt=NUM)
        fml(ws, f"C{r}", f"=C{src}", fmt=NUM)
        fml(ws, f"E{r}", f'=IF(N(C{r})=0,"х",ROUND(X{r}/C{r}*100,1))', fmt="0.0")
        self._label(r, label, italic=True, indent=3)
        self._style(r, False, False, italic=True)
        return r

    def sum_of(self, keys):
        """month_fn of the sum of the rows `keys` (same column)."""
        return lambda i: "=" + "+".join(f"{MCOLS[i]}{self.rows[k]}" for k in keys)

    def ref_row(self, sheet, row, cols):
        """month_fn reading the row `row` of another sheet through the list of its 12 columns."""
        return lambda i: f"={ref(sheet, f'{cols[i]}{row}')}"


def _layout(wb, title, label_width):
    """Re-create the sheet at its place (old draft with broken references); returns the new sheet."""
    idx = wb.index(wb[title])
    del wb[title]
    ws = wb.create_sheet(title, idx)
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = label_width
    ws.column_dimensions["B"].width = 10
    for i in range(3, 25):
        ws.column_dimensions[get_column_letter(i)].width = 10.5
    return ws


def _title(ws, text, note, top, label="Вид доходов и расходов"):
    ws["A1"] = text
    ws["A1"].font = Font(name="Times New Roman", size=14, bold=True)
    ws["A2"] = note
    ws["A2"].font = Font(name="Times New Roman", size=9, italic=True)
    for i in range(1, 3 + len(top)):
        c = ws.cell(4, i)
        c.fill = HEAD_FILL
        c.border = BORDER
        c.font = Font(name="Times New Roman", size=10, bold=True)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.cell(4, 1, label)
    ws.cell(4, 2, "Ед. изм.")
    for i, text in enumerate(top, 3):
        ws.cell(4, i, text)
    ws.row_dimensions[4].height = 34


NOTE_2026 = ("тыс. руб., суммы к оплате с НДС; поступления и платежи — в месяце начисления (изменение дебиторской и кредиторской "
             "задолженности не учитывается). Графа «2026 г.»: доходы, оплата труда и господдержка — оценка; закупки, топливо, "
             "энергия и услуги — план 2026 г. (оценка в разрезе статей отсутствует).")
TOP = ("2026 г. (оценка)", "2027 г. (план)", "2027 к 2026, %", "1 квартал", "январь", "февраль", "март", "2 квартал", "апрель", "май",
       "июнь", "3 квартал", "июль", "август", "сентябрь", "4 квартал", "октябрь", "ноябрь", "декабрь", "январь–июнь",
       "январь–сентябрь", "январь–декабрь")  # columns C..X of the monthly layout


def build_cash_monthly(wb, a, purch):
    """«баланс доходов и расходов помес»: monthly cash budget of 2027 with the 2026 estimate."""
    ws = _layout(wb, CASH_M, 72)
    _title(ws, "Баланс расходов и доходов (движение денежных средств) филиала «Бубны» на 2027 год", NOTE_2026, TOP)
    m = Monthly(ws)
    pm = [get_column_letter(P_M0 + i) for i in range(12)]  # month columns of the purchases helper
    pcol = lambda key, i: f"={ref(PURCH, f'{pm[i]}{purch['rows'][key]}')}"
    z26, plan = q(CASH_26), lambda cells: "=ROUND((" + "+".join(ref(ZAK_CMP, c) for c in cells) + ")/1000,1)"
    zero = lambda i: 0
    # ---------------------------------------------------------------- incomes
    m.head("ДОХОДЫ")
    for r75, name, key in ((8, "пшеница", "wheat"), (10, "тритикале", "triticale"), (13, "соя", "soya"), (15, "рапс", "rapeseed")):
        m.flow(key, name, "тыс. руб.", m.ref_row(REV75, r75, M75), "х", indent=2)
        m.flow(key + "_t", "   тонн", "тонн", m.ref_row(REV75, r75, HID75), "х", indent=2)
    m.flow("crops", "Растениеводство — всего", "тыс. руб.", m.ref_row(REV75, 7, M75), f"={ref(REV75, 'F7')}", bold=True, total=True)
    m.flow("milk", "молоко", "тыс. руб.", m.ref_row(REV75, 19, M75), f"={ref(REV75, 'F19')}", indent=2)
    m.flow("milk_t", "   тонн", "тонн", m.ref_row(REV75, 19, HID75), f"={ref(REV75, 'D19')}", indent=2)
    m.flow("meat", "КРС (мясо)", "тыс. руб.", m.ref_row(REV75, 20, M75), f"={ref(REV75, 'F20')}", indent=2)
    m.flow("meat_t", "   тонн", "тонн", m.ref_row(REV75, 20, HID75), f"={ref(REV75, 'D20')}", indent=2)
    m.flow("liv", "Животноводство — всего", "тыс. руб.", m.ref_row(REV75, 17, M75), f"={ref(REV75, 'F17')}", bold=True, total=True)
    m.flow("other", "Прочая продукция, работы и услуги", "тыс. руб.", m.ref_row(REV75, 23, M75), f"={ref(REV75, 'F23')}")
    m.flow("revenue", "Всего выручка от реализации", "тыс. руб.", m.ref_row(REV75, 29, M75), f"={ref(REV75, 'F29')}", bold=True, total=True)
    m.cum("revenue_c", "нарастающим итогом", m.rows["revenue"])
    m.flow("loans", "Кредитные ресурсы", "тыс. руб.", zero, f"={z26}!D45")
    m.flow("subsidy", "Государственные дотации и надбавки (в ПРИБЫЛЬ 54 доначислены до целевой чистой прибыли)", "тыс. руб.", lambda i: f"={quarter_even(a, 'subsidy', i)}", f"={ref(P54, 'D14')}")
    m.flow("lease_sub", "Субсидия на возмещение лизинговых платежей", "тыс. руб.", lambda i: f"={quarter_even(a, 'lease_sub', i)}", f"={ref(P54, 'D18')}")
    m.flow("other_inc", "Прочие доходы (продажа основных средств)", "тыс. руб.", lambda i: f"={quarter_even(a, 'inv_inc', i)}", f"={ref(P54, 'D17')}")
    inc = ("revenue", "loans", "subsidy", "lease_sub", "other_inc")
    m.flow("income", "ВСЕГО ДОХОДЫ", "тыс. руб.", m.sum_of(inc), None, bold=True, total=True)
    fml(ws, f"C{m.rows['income']}", "=" + "+".join(f"C{m.rows[k]}" for k in inc), fmt=NUM)
    # ---------------------------------------------------------------- expenses
    m.head("РАСХОДЫ")
    m.flow("payroll", "Оплата труда с отчислениями на социальные нужды", "тыс. руб.",
           lambda i: f"={a.m('fund_all_m', i)}+{a.m('contrib_m2', i)}", f"={ref(T13, 'D81')}+{ref(T13, 'D82')}")
    m.flow("purch", "Закупки товарно-материальных ценностей по плану закупок", "тыс. руб.",
           lambda i: "=" + "+".join(pcol(k, i)[1:] for k in OPERATING), plan(("B14",)), bold=True, total=True)
    for key in OPERATING:
        m.flow("p_" + key, "в т.ч. " + SERVICES[key][0], "тыс. руб.", lambda i, key=key: pcol(key, i), plan(SERVICES[key][1]), indent=2)
    m.flow("p_inv", "справочно: приобретение оборудования (инвестиционная деятельность)", "тыс. руб.",
           lambda i: pcol("eng_inv", i), "х", indent=2)
    fuel, el, works, l24 = ref(MTZ12, "J15"), ref(MTZ12, "J13"), ref(MTZ12, "J20"), q(MTZ24)
    m.flow("fuel", "Топливо (ГСМ)", "тыс. руб.",
           lambda i: f"=ROUND(({fuel}*{q_share(a, 'fuel_q', i)}+{l24}!$J$14/12)*1.2,1)", f"={z26}!D60")
    m.flow("energy", "Электроэнергия и природный газ", "тыс. руб.",
           lambda i: f"=ROUND(({el}*{q_share(a, 'el_q', i)}+({l24}!$J$11+{l24}!$J$12)/12)*1.2,1)", f"={z26}!D61")
    m.flow("services", "Работы и услуги сторонних организаций", "тыс. руб.",
           lambda i: f"=ROUND(({works}*{q_share(a, 'works_q', i)}+{l24}!$J$19/12)*1.2,1)", f"={z26}!D68")
    m.flow("smeta", "Прочие расходы текущей деятельности (смета потребления)", "тыс. руб.", lambda i: f"={quarter_even(a, 'smeta', i)}", f"={ref(P54, 'D13')}")
    m.flow("lease", "Лизинговые платежи", "тыс. руб.", lambda i: f"={quarter_even(a, 'lease_pay', i)}", f"={ref(P54, 'D19')}")
    m.flow("interest", "Проценты по кредитам", "тыс. руб.", lambda i: f"={quarter_even(a, 'interest', i)}", f"={ref(P54, 'D20')}")
    m.flow("principal", "Погашение кредитов (в исходных данных на 2027 г. отсутствует)", "тыс. руб.", zero, f"={z26}!D69")
    exp = ("payroll", "purch", "fuel", "energy", "services", "smeta", "lease", "interest", "principal")
    m.flow("expense", "ВСЕГО РАСХОДЫ", "тыс. руб.", m.sum_of(exp), None, bold=True, total=True)
    fml(ws, f"C{m.rows['expense']}", "=" + "+".join(f"C{m.rows[k]}" for k in exp), fmt=NUM)
    # ---------------------------------------------------------------- balance
    m.head("БАЛАНС ДЕНЕЖНЫХ СРЕДСТВ")
    inc_c, exp_c = m.rows["income"], m.rows["expense"]
    m.flow("net", "Баланс (доходы − расходы) за месяц", "тыс. руб.",
           lambda i: f"={MCOLS[i]}{inc_c}-{MCOLS[i]}{exp_c}", f"=C{inc_c}-C{exp_c}", bold=True)
    m.cum("net_c", "нарастающим итогом", m.rows["net"])
    r = m.r
    m.rows["cash0"] = r
    m.r += 1
    m._label(r, "Остаток денежных средств на начало года (ТЗ п. 4.5)", "тыс. руб.", indent=1)
    m._style(r, True, False)
    put(ws, f"C{r}", "х")
    fml(ws, f"D{r}", f"={a.a('cash_start')}", fmt=NUM)
    put(ws, f"E{r}", "х")
    net_c, start = m.rows["net_c"], a.a("cash_start")
    m.flow("cash", "Остаток денежных средств на конец месяца (без финансирования УП «МИНГАЗ»)", "тыс. руб.",
           lambda i: f"={start}+{MCOLS[i]}{net_c}", f"={start}+C{net_c}", bold=True, total=True, agg="last")
    m.flow("need", "Потребность в средствах УП «МИНГАЗ» на конец месяца (до нулевого остатка)", "тыс. руб.",
           lambda i: f"=MAX(0,-{MCOLS[i]}{m.rows['cash']})", f"=MAX(0,-C{m.rows['cash']})", bold=True, agg="last")
    m.flow("excess", "Свободный остаток на конец месяца (возврат средств УП «МИНГАЗ»)", "тыс. руб.",
           lambda i: f"=MAX(0,{MCOLS[i]}{m.rows['cash']})", f"=MAX(0,C{m.rows['cash']})", agg="last")
    m.flow("net_nosub", "Баланс за месяц без доначисленных дотаций (строка выше минус дотации)", "тыс. руб.",
           lambda i: f"={MCOLS[i]}{m.rows['net']}-{MCOLS[i]}{m.rows['subsidy']}", f"=C{m.rows['net']}-C{m.rows['subsidy']}")
    m.cum("net_nosub_c", "нарастающим итогом", m.rows["net_nosub"])
    for key in ("cash", "need", "excess"):
        put(ws, f"E{m.rows[key]}", "х")
    m.head("СПРАВОЧНО (вне текущего денежного потока филиала)")
    m.flow("invest", "Инвестиции в основной капитал (с НДС), по листу «инвест» формы сх", "тыс. руб.", lambda i: f"={a.m('invest_m', i)}", 11670)
    m.flow("mingaz", "в т.ч. за счёт средств УП «МИНГАЗ» (финансовая помощь)", "тыс. руб.",
           lambda i: f"={a.a('help_total')}*{a.m('invest_m', i)}/{a.a('invest_total')}", f"={a.a('help_total')}", indent=2)
    m.flow("depr", "Амортизация (источник инвестиций за счёт собственных средств)", "тыс. руб.",
           lambda i: f"={a.m('depr_m', i)}", f"={ref(T13, 'D80')}")
    sign_block(ws, m.r + 1, roles=("director", "economist"), label_col="A", line_col="G")
    ws.print_area = f"{q(CASH_M)}!$A$1:$X${m.r + 5}"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.freeze_panes = "C5"
    return m.rows


def build_cash_year(wb, rows):
    """«Баланс»: the same budget by quarters and cumulative periods (reads the monthly sheet). Returns the rows of the annual sheet."""
    ws = _layout(wb, CASH_Y, 74)
    _title(ws, "Баланс расходов и доходов (движение денежных средств) филиала «Бубны» на 2027 год",
           "тыс. руб., с НДС; нарастающим итогом. Состав статей и источники — лист «баланс доходов и расходов помес».",
           ("2026 г. (оценка)", "2027 г. (план)", "2027 к 2026, %", "январь–март", "январь–июнь", "январь–сентябрь", "январь–декабрь"))
    keys = ("crops", "liv", "other", "revenue", "loans", "subsidy", "lease_sub", "other_inc", "income",
            "payroll", "purch", "p_zoo", "p_vet", "p_agro", "p_eng", "p_canteen", "fuel", "energy", "services", "smeta", "lease",
            "interest", "principal", "expense", "net", "cash0", "cash", "need", "excess", "net_nosub", "invest", "mingaz", "depr")
    sections = {"crops": "ДОХОДЫ", "payroll": "РАСХОДЫ", "net": "БАЛАНС ДЕНЕЖНЫХ СРЕДСТВ", "invest": "СПРАВОЧНО (вне текущего денежного потока филиала)"}
    src, r, year_rows = wb[CASH_M], 5, {}
    for key in keys:
        if key in sections:
            for i in range(1, 10):
                c = ws.cell(r, i)
                c.fill = HEAD_FILL
                c.border = BORDER
            c = ws.cell(r, 1, sections[key])
            c.font = Font(name="Times New Roman", size=12, bold=True)
            r += 1
        sr = rows[key]
        year_rows[key] = r
        bold = bool(src[f"A{sr}"].font.bold)
        total = src[f"X{sr}"].fill.fill_type == "solid"
        for i in range(1, 10):
            c = ws.cell(r, i)
            c.border = BORDER
            if total:
                c.fill = TOTAL_FILL
        c = ws.cell(r, 1, str(src[f"A{sr}"].value).strip())
        c.font = Font(name="Times New Roman", size=11, bold=bold)
        c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws.cell(r, 2, src[f"B{sr}"].value).font = Font(name="Times New Roman", size=11)
        for ci, mcol in zip(range(3, 10), ("C", "D" if key == "cash0" else "X", "E", "F", "V", "W", "X")):
            c = ws.cell(r, ci)
            c.border = BORDER
            if key == "cash0" and ci > 4:  # the opening balance has no periods
                c.value, c.number_format = "х", "General"
            else:
                c.value = f"={ref(CASH_M, f'{mcol}{sr}')}"
                c.number_format = "0.0" if mcol == "E" else NUM
            c.font = Font(name="Times New Roman", size=11, bold=bold)
            c.alignment = Alignment(horizontal="right" if key != "cash0" or ci == 4 else "center", vertical="center")
        if key == "cash0":
            ws.cell(r, 3).value = "х"
        r += 1
    sign_block(ws, r + 1, roles=("director", "economist"), label_col="A", line_col="F")
    ws.print_area = f"{q(CASH_Y)}!$A$1:$I${r + 5}"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    return year_rows


def fix_cash_2026(wb):
    """«баланс д и р помес 2026» (the cash budget of the last year): guard the growth column of the draft, update the title. The
    references of the draft to the former annual budget «Баланс» and to the sheets rebuilt for 2027 are frozen by freeze_refs."""
    ws = wb[CASH_26]
    ws["A9"] = "Баланс расходов и доходов филиала «Бубны» на 2026 год (план с уточнением ожидаемого исполнения), тыс. руб."
    for r in range(15, 75):
        c = ws[f"E{r}"]
        if isinstance(c.value, str) and c.value.startswith("="):
            c.value = f'=IF(OR(N(C{r})=0,N(D{r})=0),"х",ROUND(D{r}/C{r}*100,1))'
    ws.print_area = f"{q(CASH_26)}!$A$1:$Z$79"
    return ws
