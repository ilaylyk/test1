"""The calculator workbook 2027-2030: the three sheets of 2027 as they are, a copy of each for 2028, 2029 and 2030 with
the inputs of the plan, and «СВОД 2027-2030» in front — the indicators of the form by years, every figure a link to the
sheets of its year.

The sheets of a forecast year are copies of the sheets of 2027 (formulas, styles, widths, print setup), so the customer
sees the calculator he knows; only the typed inputs, the titles and the references to the sheets of the same year are new.
The divisions of the copies are guarded (no #DIV/0! in the months without sales); in 2027 they are left as they are.
"""
from __future__ import annotations

from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Alignment
from openpyxl.worksheet.properties import PageSetupProperties

from . import model as m
from .rules import ru
from .styling import copy_style

SUMMARY = "СВОД 2027-2030"
YEARS = (2027, 2028, 2029, 2030)
MILK_SOURCE_LABEL = "тонн в физическом весе\n(форма сх 2026-2030: реализация молока)"
# The rows where a cumulative column shows a ratio: the row -> (the numerator, the denominator)
RATIO_ROWS = {"rev": {m.rev_row("milk", "price"): (m.rev_row("milk", "rev"), m.rev_row("milk", "credited")),
                      m.rev_row("milk", "vat"): (m.rev_row("milk", "rev_vat"), m.rev_row("milk", "credited"))},
              "cost": {}, "profit": {}}
for _name in ("meat", "rape", "grain"):
    RATIO_ROWS["rev"][m.rev_row(_name, "price")] = (m.rev_row(_name, "rev"), m.rev_row(_name, "tonnes"))
    RATIO_ROWS["rev"][m.rev_row(_name, "vat")] = (m.rev_row(_name, "rev_vat"), m.rev_row(_name, "tonnes"))
for _name in m.PRODUCTS:
    RATIO_ROWS["cost"][m.COST_UNIT[_name]] = (m.COST_UNIT[_name] + 1, m.COST_CREDITED_ROW if _name == "milk" else m.COST_TONNES[_name])
for _first in m.PROFIT_BLOCKS.values():
    RATIO_ROWS["profit"][_first + 4] = (_first + 3, _first + 2)
RATIO_ROWS["profit"][m.SALES_MARGIN_ROW] = (43, 40)
RATIO_ROWS["profit"][51] = (50, 49)  # «КОНТРОЛЬ»
RATIO_ROWS["profit"][59] = (58, 57)
STRAY_COST_CELL = "Y21"  # a lone number of the cost sheet of 2027 that belongs to no table


def ratio(numerator: str, denominator: str) -> str:
    """A division that shows nothing instead of #DIV/0! when there is nothing to divide by."""
    return f'=IF({denominator}=0,"",{numerator}/{denominator})'


def clone_year(wb, year: int) -> dict[str, object]:
    """Copies the three sheets of 2027 for a year and points them at each other."""
    sh = m.titles(year)
    renames = [(f"'{old}'!", f"'{new}'!") for old, new in zip(m.titles(2027).values(), sh.values())]
    sheets = {}
    for kind, title_2027 in m.titles(2027).items():
        ws = wb.copy_worksheet(wb[title_2027])
        ws.title = sh[kind]
        ws.sheet_view.tabSelected = False  # a copied «selected» tab would open the sheets as a group
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("="):
                    for old, new in renames:
                        c.value = c.value.replace(old, new)
        sheets[kind] = ws
    rev, cost, profit = sheets["rev"], sheets["cost"], sheets["profit"]
    for ws in (rev, cost, profit):
        ws["C3"] = f"{year} год"
    profit["A2"] = str(wb[m.titles(2027)["profit"]]["A2"].value).replace("2027", str(year))
    guard_ratios(rev, RATIO_ROWS["rev"])
    guard_ratios(cost, RATIO_ROWS["cost"])
    guard_ratios(profit, RATIO_ROWS["profit"], known_defects={"E24"})
    return sheets


def guard_ratios(ws, rows: dict[int, tuple[int, int]], known_defects: set[str] = frozenset()) -> None:
    """Every ratio among the formulas of these rows becomes a guarded one; the formula that was there must have been that
    ratio (E24 of the profit sheet of 2027 is the exception: it refers to the cost sheet instead of dividing)."""
    for row, (num, den) in rows.items():
        for col in m.ALL_COLS:  # a typed cell (a price of a month) is left alone
            cell = ws[f"{col}{row}"]
            old = cell.value
            if isinstance(old, str) and old.startswith("="):
                if old != f"={col}{num}/{col}{den}" and cell.coordinate not in known_defects:
                    raise SystemExit(f"{ws.title}!{cell.coordinate}: {old!r} is not the ratio {col}{num}/{col}{den} — "
                                     "not the layout of the calculator of 2027")
                cell.value = ratio(f"{col}{num}", f"{col}{den}")


def write_inputs(sheets: dict[str, object], inputs: m.Inputs) -> None:
    """The months of the typed rows of the three sheets: the blue figures of the calculator."""
    rev, cost = sheets["rev"], sheets["cost"]

    def put(ws, row: int, values: list) -> None:
        for col, value in zip(m.MONTH_COLS, values):
            ws[f"{col}{row}"] = m.number(value)

    for name in m.PRODUCTS:
        p = inputs.products[name]
        put(rev, m.rev_row(name, "tonnes"), p.tonnes)
        put(rev, m.rev_row(name, "price"), p.price)
        put(rev, m.rev_row(name, "vat"), p.price_vat)
        put(cost, m.COST_UNIT[name], p.cost)
    put(rev, m.OTHER_REV_ROWS["rev"], inputs.other_rev)
    put(rev, m.OTHER_REV_ROWS["rev_vat"], inputs.other_rev_vat)
    put(cost, m.OTHER_COST_ROW, inputs.other_cost)
    rev[m.FAT_CELL] = m.number(inputs.fat)
    rev["B5"] = MILK_SOURCE_LABEL
    cost[STRAY_COST_CELL] = None
    for name in ("meat", "rape", "grain"):  # the tonnes of the forecast years carry a tenth: show it, as December of 2027 does
        for col in m.ALL_COLS:
            rev[f"{col}{m.rev_row(name, 'tonnes')}"].number_format = "#,##0.0"


# ---- the summary sheet ---------------------------------------------------------------------------------

SUMMARY_COLS = {2027: "C", 2028: "D", 2029: "E", 2030: "F"}  # A: the indicator, B: the unit, G: the row of the form
WIDTHS = {"A": 56, "B": 9, "C": 13, "D": 13, "E": 13, "F": 13, "G": 13}


def summary_rows() -> list[tuple]:
    """(the kind of the row, the label, the unit, the number format, the formula for a year, the row of the form)."""
    th = "='{rev}'!Y{n} / 1000"
    return [
        ("section", "Реализация продукции, тонн", "", None, None, None),
        ("row", "Молоко (физический вес)", "т", "#,##0", lambda y: f"='{y['rev']}'!Y5", 18),
        ("row", "КРС на убой", "т", "#,##0", lambda y: f"='{y['rev']}'!Y11", 19),
        ("row", "Рапс", "т", "#,##0.0", lambda y: f"='{y['rev']}'!Y16", None),
        ("row", "Зерновые", "т", "#,##0.0", lambda y: f"='{y['rev']}'!Y21", None),
        ("section", "Финансовый результат, тыс. руб.", "", None, None, None),
        ("row", "Выручка от реализации с НДС", "тыс. руб.", "#,##0.0", lambda y: th.format(rev=y["rev"], n=29), 46),
        ("row", "Выручка от реализации без НДС", "тыс. руб.", "#,##0.0", lambda y: th.format(rev=y["rev"], n=28), 47),
        ("row", "Себестоимость реализованной продукции", "тыс. руб.", "#,##0.0", lambda y: f"='{y['cost']}'!Y19 / 1000", 48),
        ("row", "Прибыль от реализации", "тыс. руб.", "#,##0.0", lambda y: f"='{y['profit']}'!Y43 / 1000", 49),
        ("row", "в том числе растениеводство", "тыс. руб.", "#,##0.0", lambda y: f"='{y['profit']}'!Y33 / 1000", 50),
        ("row", "в том числе животноводство", "тыс. руб.", "#,##0.0", lambda y: f"='{y['profit']}'!Y18 / 1000", 51),
        ("row", "в том числе прочая реализация", "тыс. руб.", "#,##0.0", lambda y: f"='{y['profit']}'!Y38 / 1000", None),
        ("section", "Рентабельность, %", "", None, None, None),
        ("row", "Рентабельность реализованной продукции", "%", "0.0", lambda y: f"='{y['profit']}'!Y44 * 100", 52),
        ("row", "Рентабельность продаж", "%", "0.0", lambda y: f"='{y['profit']}'!Y53 * 100", 54),
        ("section", "Среднегодовые цена и себестоимость за тонну, руб. без НДС", "", None, None, None),
        ("row", "Молоко: цена (зачётный вес)", "руб./т", "#,##0.00", lambda y: ratio(f"'{y['rev']}'!Y9", f"'{y['rev']}'!Y6"), None),
        ("row", "Молоко: себестоимость (зачётный вес)", "руб./т", "#,##0.00", lambda y: ratio(f"'{y['cost']}'!Y8", f"'{y['rev']}'!Y6"), None),
        ("row", "Мясо: цена", "руб./т", "#,##0.00", lambda y: ratio(f"'{y['rev']}'!Y14", f"'{y['rev']}'!Y11"), None),
        ("row", "Мясо: себестоимость", "руб./т", "#,##0.00", lambda y: ratio(f"'{y['cost']}'!Y11", f"'{y['rev']}'!Y11"), None),
        ("row", "Рапс: цена", "руб./т", "#,##0.00", lambda y: ratio(f"'{y['rev']}'!Y19", f"'{y['rev']}'!Y16"), None),
        ("row", "Рапс: себестоимость", "руб./т", "#,##0.00", lambda y: ratio(f"'{y['cost']}'!Y14", f"'{y['rev']}'!Y16"), None),
        ("row", "Зерновые: цена", "руб./т", "#,##0.00", lambda y: ratio(f"'{y['rev']}'!Y24", f"'{y['rev']}'!Y21"), None),
        ("row", "Зерновые: себестоимость", "руб./т", "#,##0.00", lambda y: ratio(f"'{y['cost']}'!Y17", f"'{y['rev']}'!Y21"), None),
    ]


def notes(plan: m.Plan, price_notes: list[str], base: m.Inputs, base_totals: m.Totals) -> list[str]:
    """«Допущения расчёта»: where the tonnes come from and what the rules make of the prices and the costs."""
    t = plan.targets
    sold = "; ".join(f"{y} — {ru(t[y].milk_t)} и {ru(t[y].meat_t, '0.1')} т" for y in YEARS[1:])
    meat = base.products["meat"].cost
    return [
        f"Реализация молока и КРС — план формы сх 2026-2030 (строки 18–19): {sold}. По месяцам — в долях 2027 года.",
        f"Рапс и зерновые — в доле от валового сбора формы (строки 34–36), что и в 2027 году: рапс — {ru(plan.rape_share * 100, '0.1')} % "
        f"сбора, зерновые — {ru(plan.grain_share * 100, '0.1')} % сбора зерновых и кукурузы, то есть +3 % / +5 % / +5 % к 2027 году.",
        *price_notes,
        f"Отсчёт себестоимости — среднегодовая 2027 года (мясо — {ru(sum(meat, m.ZERO) / len(meat), '0.01')} руб./т: в калькуляторе 2027 "
        f"она меняется от {ru(min(meat), '0.01')} до {ru(max(meat), '0.01')} в течение года).",
        "Молоко оплачивается в зачётном весе (жирность 3,9 % к базисной 3,6 %), НДС — 10 %: как в калькуляторе 2027.",
        "Голубым шрифтом — вводимые данные, жёлтая заливка — себестоимость; итог года — колонка «Y» листа каждого года.",
    ]


def add_summary(wb, plan: m.Plan, price_notes: list[str], base: m.Inputs, base_totals: m.Totals) -> None:
    src = wb[m.titles(2027)["rev"]]
    ws = wb.create_sheet(SUMMARY, 0)
    for col, width in WIDTHS.items():
        ws.column_dimensions[col].width = width
    plain, boxed, header = src["V1"], src["C9"], src["C4"]

    def line(row: int, text: str, height: float, style, horizontal: str) -> None:
        ws.merge_cells(f"A{row}:G{row}")
        cell = ws[f"A{row}"]
        cell.value = text
        copy_style(style, cell)
        cell.alignment = Alignment(horizontal=horizontal, vertical="center", wrap_text=True)
        ws.row_dimensions[row].height = height

    line(1, str(src["V1"].value), 18, plain, "right")
    line(2, "КАЛЬКУЛЯТОР ВЫРУЧКИ, СЕБЕСТОИМОСТИ И ПРИБЫЛИ — СВОД 2027-2030", 39, src["A2"], "center")
    line(3, "Показатели формы сх 2026-2030 (лист «ТЭП») по годам: 2027 — калькулятор 2027, 2028-2030 — расчёт к плану", 30, header, "center")

    for ci, text in enumerate(("Показатель", "Ед. изм.", "2027 год", "2028 год", "2029 год", "2030 год", "Строка формы «ТЭП»"), 1):
        copy_style(header, ws.cell(row=5, column=ci, value=text))
    ws.row_dimensions[5].height = 30

    r = 6
    for kind, label, unit, fmt, formula, form_row in summary_rows():
        if kind == "section":
            ws.merge_cells(f"A{r}:G{r}")
            cell = ws[f"A{r}"]
            cell.value = label
            copy_style(src["A28"], cell)
            cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            ws.row_dimensions[r].height = 20
        else:
            for ci in range(1, 8):
                copy_style(boxed, ws.cell(row=r, column=ci))
            ws[f"A{r}"], ws[f"B{r}"] = label, unit
            ws[f"A{r}"].alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            for year, col in SUMMARY_COLS.items():
                cell = ws[f"{col}{r}"]
                cell.value = formula(m.titles(year))
                cell.number_format = fmt
            if form_row:
                ws[f"G{r}"] = form_row
            ws.row_dimensions[r].height = 20
        r += 1

    r += 1
    ws.merge_cells(f"A{r}:G{r}")
    cell = ws[f"A{r}"]
    cell.value = "Допущения расчёта 2028-2030"
    copy_style(src["A28"], cell)
    cell.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[r].height = 20
    width = sum(WIDTHS.values()) * 0.85  # characters a line of the merged A:G holds in Calibri 11
    for text in notes(plan, price_notes, base, base_totals):
        r += 1
        line(r, text, 18 * max(1, -(-len(text) // int(width))), plain, "left")
    ws.freeze_panes = "C6"
    ws.sheet_view.zoomScale = 100
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 1  # the summary on one page
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.print_area = f"A1:G{r}"


# ---- the whole workbook ---------------------------------------------------------------------------------

def build(src: Path, form: Path, out: Path, economies: dict[int, m.Economy], price_notes: list[str]) -> dict[int, m.Totals]:
    """The workbook from the calculator of 2027 and the plan of the form; returns the totals of every year."""
    wb = load_workbook(src)
    m.check_layout(wb, 2027)
    base = m.read_inputs(wb, 2027)
    base_totals = m.compute(base)
    m.check_against_cache(load_workbook(src, data_only=True), 2027, base_totals)
    wf, wv = load_workbook(form), load_workbook(form, data_only=True)
    plan = m.read_plan(wf[m.FORM_SHEET], wv[m.FORM_SHEET], base)
    totals = m.all_totals(base, plan, economies)
    for year in YEARS[1:]:
        inputs = m.plan_year(base, base_totals, plan.targets[year], economies.get(year))
        write_inputs(clone_year(wb, year), inputs)
        assert m.compute(inputs) == totals[year]
    add_summary(wb, plan, price_notes, base, base_totals)
    for ws in wb.worksheets:  # the summary opens first and alone
        ws.sheet_view.tabSelected = ws.title == SUMMARY
    wb.active = 0
    wb.calculation.fullCalcOnLoad = True
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)
    return totals
