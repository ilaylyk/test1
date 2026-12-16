"""Checks of the built files against the model and against the originals.

`check_calculator` and `check_form` return the list of the problems they found (empty = everything is as it must be):
the annual cells of every year equal the model, the sheets of 2027 are as they were in the customer's file, the form
holds what the calculator shows and differs from the original only in the cells that were meant to change.
"""
from __future__ import annotations

from pathlib import Path

from openpyxl import load_workbook

from . import build_calc as bc
from . import build_form as bf
from . import model as m
from .styling import cell_style

ERRORS = ("#DIV/0!", "#N/A", "#NAME?", "#NULL!", "#NUM!", "#REF!", "#VALUE!")


def _close(shown, expected: m.Decimal, tolerance: str = "0.005") -> bool:
    return isinstance(shown, (int, float)) and not isinstance(shown, bool) and abs(m.dec(shown) - expected) <= m.Decimal(tolerance)


def _sheet_shape(ws) -> tuple:
    """What has to stay the same in a sheet that is not redesigned."""
    widths = {k: round(v.width, 2) for k, v in ws.column_dimensions.items() if v.width}
    heights = {k: (v.height, bool(v.hidden)) for k, v in ws.row_dimensions.items() if v.height or v.hidden}
    setup = ws.page_setup
    return (sorted(str(r) for r in ws.merged_cells.ranges), ws.freeze_panes, widths, heights, str(ws.print_area),
            setup.orientation, setup.scale, setup.fitToWidth, setup.fitToHeight, setup.paperSize,
            bool(ws.sheet_properties.pageSetUpPr and ws.sheet_properties.pageSetUpPr.fitToPage),
            ws.sheet_view.zoomScale, round(ws.page_margins.left, 4), round(ws.page_margins.right, 4))


def _errors(ws_values) -> list[str]:
    return [c.coordinate for row in ws_values.iter_rows() for c in row if isinstance(c.value, str) and c.value in ERRORS]


def _differ(ws_a, ws_b) -> list[str]:
    """The cells whose value or style differs between two sheets."""
    differ = []
    for r in range(1, max(ws_a.max_row, ws_b.max_row) + 1):
        for c in range(1, max(ws_a.max_column, ws_b.max_column) + 1):
            a, b = ws_a.cell(row=r, column=c), ws_b.cell(row=r, column=c)
            if (a.value is not None or b.value is not None or a.has_style or b.has_style) and cell_style(a) != cell_style(b):
                differ.append(a.coordinate)
    return differ


def summary_expected(t: m.Totals) -> dict[str, m.Decimal]:
    """The label of a row of «СВОД» -> what it must show for a year."""
    names = (("milk", "Молоко: цена (зачётный вес)", "Молоко: себестоимость (зачётный вес)"), ("meat", "Мясо: цена", "Мясо: себестоимость"),
             ("rape", "Рапс: цена", "Рапс: себестоимость"), ("grain", "Зерновые: цена", "Зерновые: себестоимость"))
    price = {label: t.rev[name] / t.paid[name] for name, label, _ in names}
    cost = {label: t.cost[name] / t.paid[name] for name, _, label in names}
    return {
        "Молоко (физический вес)": t.tonnes["milk"], "КРС на убой": t.tonnes["meat"], "Рапс": t.tonnes["rape"], "Зерновые": t.tonnes["grain"],
        "Выручка от реализации с НДС": t.rev_vat_total / m.THOUSAND, "Выручка от реализации без НДС": t.rev_total / m.THOUSAND,
        "Себестоимость реализованной продукции": t.cost_total / m.THOUSAND, "Прибыль от реализации": t.profit_total / m.THOUSAND,
        "в том числе растениеводство": t.profit_plant / m.THOUSAND, "в том числе животноводство": t.profit_livestock / m.THOUSAND,
        "в том числе прочая реализация": t.profit_other / m.THOUSAND,
        "Рентабельность реализованной продукции": t.profitability * 100, "Рентабельность продаж": t.sales_profitability * 100,
        **price, **cost,
    }


def check_calculator(final: Path, original: Path, totals: dict[int, m.Totals], plan: m.Plan, economies: dict[int, m.Economy]) -> list[str]:
    problems = []
    wv, wf, wo = load_workbook(final, data_only=True), load_workbook(final), load_workbook(original)
    wov = load_workbook(original, data_only=True)

    expected_sheets = [bc.SUMMARY] + [title for year in bc.YEARS for title in m.titles(year).values()]
    if wf.sheetnames != expected_sheets:
        problems.append(f"the sheets are {wf.sheetnames}, expected {expected_sheets}")
    if wf.active.title != bc.SUMMARY or [ws.title for ws in wf.worksheets if ws.sheet_view.tabSelected] != [bc.SUMMARY]:
        problems.append(f"{bc.SUMMARY} is not the sheet that opens")

    for year in bc.YEARS:  # every annual cell of every year is what the model computes
        for (title, cell), expected in m.annual_cells(totals[year], year).items():
            if not _close(wv[title][cell].value, expected):
                problems.append(f"{title}!{cell}: {wv[title][cell].value!r}, the model computes {expected}")

    own_errors = {title: set(_errors(wov[title])) for title in m.titles(2027).values()}  # the #DIV/0! of 2027 are the customer's
    for year in bc.YEARS:
        for title in m.titles(year).values():
            extra = set(_errors(wv[title])) - (own_errors[title] if year == 2027 else set())
            if extra:
                problems.append(f"{title}: errors in {sorted(extra)}")
    if _errors(wv[bc.SUMMARY]):
        problems.append(f"{bc.SUMMARY}: errors in {_errors(wv[bc.SUMMARY])}")

    for title in m.titles(2027).values():  # the sheets of 2027 are the customer's own, untouched
        if _sheet_shape(wf[title]) != _sheet_shape(wo[title]):
            problems.append(f"{title}: the shape of the sheet differs from the original")
        for coordinate in _differ(wo[title], wf[title]):
            problems.append(f"{title}!{coordinate} differs from the original")

    base = m.read_inputs(wo, 2027)
    for year in bc.YEARS[1:]:  # the typed inputs are the plan, the formulas point at the sheets of their own year
        wanted = m.plan_year(base, totals[2027], plan.targets[year], economies.get(year))
        if m.read_inputs(wf, year) != wanted:
            problems.append(f"{year}: the typed inputs differ from the plan")
        for title in m.titles(year).values():
            refs = [c.coordinate for row in wf[title].iter_rows() for c in row
                    if isinstance(c.value, str) and c.value.startswith("=") and "2027" in c.value]
            if refs:
                problems.append(f"{title}: formulas refer to the sheets of 2027: {refs[:5]}")
            if wf[title]["C3"].value != f"{year} год":
                problems.append(f"{title}: C3 is {wf[title]['C3'].value!r}")

    labels = {label for kind, label, *_ in bc.summary_rows() if kind == "row"}
    form_rows = {label: row for kind, label, _unit, _fmt, _f, row in bc.summary_rows() if kind == "row"}
    for r in range(1, wf[bc.SUMMARY].max_row + 1):  # every figure of «СВОД» is that of its year
        label = str(wv[bc.SUMMARY][f"A{r}"].value or "")
        if label not in labels:
            continue
        for year, col in bc.SUMMARY_COLS.items():
            expected = summary_expected(totals[year])[label]
            if not _close(wv[bc.SUMMARY][f"{col}{r}"].value, expected):
                problems.append(f"{bc.SUMMARY}!{col}{r} ({label}): {wv[bc.SUMMARY][f'{col}{r}'].value!r}, expected {expected}")
        shown = wv[bc.SUMMARY][f"G{r}"].value
        if (shown is not None) != (form_rows[label] is not None) or (shown is not None and int(shown) != form_rows[label]):
            problems.append(f"{bc.SUMMARY}!G{r} ({label}): {shown!r}, expected the row {form_rows[label]} of the form")
    return problems


def check_form(final: Path, original: Path, figures: dict[int, dict], headcount: dict[int, m.Decimal] | None, fix_2027: bool) -> list[str]:
    problems = []
    wv, wf, wo = load_workbook(final, data_only=True), load_workbook(final), load_workbook(original)
    sheet, new, old = wv[m.FORM_SHEET], wf[m.FORM_SHEET], wo[m.FORM_SHEET]
    if _sheet_shape(new) != _sheet_shape(old):
        problems.append("the shape of the sheet differs from the original")

    allowed = {f"{m.FORM_YEAR_COLS[y]}{r}" for y in bf.YEARS for r in (*bf.TYPED.values(), *bf.DERIVED)}
    allowed |= {f"{m.FORM_YEAR_COLS[y]}55" for y in bf.YEARS} if headcount is not None else set()
    allowed |= {"F51"} if fix_2027 else set()
    changed = set(bf.changed_cells(old, new, max(old.max_row, new.max_row), max(old.max_column, new.max_column)))
    if changed != allowed:
        problems.append(f"cells that differ from the original but should not: {sorted(changed - allowed)}; "
                        f"should differ but do not: {sorted(allowed - changed)}")

    rows = (*bf.TYPED.values(), *bf.DERIVED)
    for year in bf.YEARS:  # the form shows the calculator, rounded as the column of 2027 is
        f, col, prev = figures[year], m.FORM_YEAR_COLS[year], m.FORM_YEAR_COLS[year - 1]
        for key, row in bf.TYPED.items():
            if not _close(sheet[f"{col}{row}"].value, f[key]):
                problems.append(f"{m.FORM_SHEET}!{col}{row}: {sheet[f'{col}{row}'].value!r}, expected {f[key]}")
        if not _close(sheet[f"{col}49"].value, f["profit"]):
            problems.append(f"{m.FORM_SHEET}!{col}49: {sheet[f'{col}49'].value!r}, expected {f['profit']}")
        if headcount is not None and not _close(sheet[f"{col}55"].value, headcount[year]):
            problems.append(f"{m.FORM_SHEET}!{col}55: {sheet[f'{col}55'].value!r}, expected {headcount[year]}")
        per_worker = m.dec(sheet[f"{col}46"].value) / m.dec(sheet[f"{col}55"].value)
        if not _close(sheet[f"{col}57"].value, per_worker, "0.000001"):
            problems.append(f"{m.FORM_SHEET}!{col}57: {sheet[f'{col}57'].value!r}, expected {per_worker}")
        pct = m.PERCENT_COLS[year][0] if isinstance(m.PERCENT_COLS[year], tuple) else m.PERCENT_COLS[year]
        for row in rows:  # «% ... к предыдущему году»
            base_value = sheet[f"{prev}{row}"].value
            if isinstance(base_value, (int, float)) and base_value and isinstance(old[f"{pct}{row}"].value, str):
                expected = m.dec(sheet[f"{col}{row}"].value) / m.dec(base_value) * 100
                if not _close(sheet[f"{pct}{row}"].value, expected, "0.000001"):
                    problems.append(f"{m.FORM_SHEET}!{pct}{row}: {sheet[f'{pct}{row}'].value!r}, expected {expected}")
    for row in rows:  # «% 2030 к 2025»
        base_value = sheet[f"C{row}"].value
        if isinstance(base_value, (int, float)) and base_value and isinstance(old[f"O{row}"].value, str):
            expected = m.dec(sheet[f"M{row}"].value) / m.dec(base_value) * 100
            if not _close(sheet[f"O{row}"].value, expected, "0.000001"):
                problems.append(f"{m.FORM_SHEET}!O{row}: {sheet[f'O{row}'].value!r}, expected {expected}")
    if fix_2027 and sheet["F51"].value != int(figures[2027]["livestock"]):
        problems.append(f"{m.FORM_SHEET}!F51: {sheet['F51'].value!r}, expected the livestock profit of the calculator")
    if _errors(sheet):
        problems.append(f"{m.FORM_SHEET}: errors in {_errors(sheet)}")
    return problems
