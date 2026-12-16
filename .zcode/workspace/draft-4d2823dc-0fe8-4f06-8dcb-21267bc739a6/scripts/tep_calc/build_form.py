"""The form with 2028-2030 counted by the calculator.

The copy of the filled form gets in the columns of 2028-2030 what the calculator shows for these years: rows 46-52 and 54,
the figures typed as in the column of 2027 (thousand rubles as whole numbers, the percentages to a tenth). The rows the
form counts itself follow its own formulas of the earlier columns: the profit = the revenue − the cost (as D49) and the
revenue per a worker = the revenue with VAT / the headcount (as F57). The columns «% ... к ...» stay as they are.

Nothing else is touched: not the layout, not the rows that are no part of this calculator (the headcount, the wages, the
net profit, the value added, the funds of the RUPs) — they keep what the form had.
"""
from __future__ import annotations

from pathlib import Path

from openpyxl import load_workbook

from . import model as m
from .styling import cell_style

YEARS = (2028, 2029, 2030)
TYPED = {  # the rows that take the figures of the calculator: the row -> the key of form_figures
    "rev_vat": 46, "rev": 47, "cost": 48, "plant": 50, "livestock": 51, "profitability": 52, "sales": 54,
}
DERIVED = {  # the rows the form counts itself: the row -> the formula for the column of a year
    49: lambda col: f"={col}47-{col}48",
    57: lambda col: f"={col}46/{col}55",
}
LABELS = {
    46: "Выручка от реализации  с НДС", 47: "Выручка от реализации  без НДС", 48: "Себестоимость реализованной продукции",
    49: "Прибыль(+)/убыток(-) от реализации", 50: "в том числе продукции растениеводства", 51: "продукции животноводства",
    52: "Рентабельность реализованной продукции", 54: "Рентабельность продаж", 55: "Среднесписочная численность работающих",
    57: "Выручка  в расчете на 1 среднесписочного работника",
}
BASE_COL = "F"  # 2027: the column whose number formats the new figures follow


def changed_cells(ws_before, ws_after, max_row: int, max_col: int) -> list[str]:
    """The coordinates where the value or the style of a cell differs between two versions of the sheet."""
    changed = []
    for row in range(1, max_row + 1):
        for col in range(1, max_col + 1):
            before, after = ws_before.cell(row=row, column=col), ws_after.cell(row=row, column=col)
            if (before.value is not None or after.value is not None or before.has_style or after.has_style) \
                    and cell_style(before) != cell_style(after):
                changed.append(before.coordinate)
    return changed


def fill(ws, figures: dict[int, dict], headcount: dict[int, m.Decimal] | None = None, fix_2027: bool = False) -> list[str]:
    """Writes the forecast years into the sheet of the form; returns the list of the edits («I46: 18308.2 -> 18328»)."""
    for r, label in LABELS.items():
        if str(ws[f"A{r}"].value or "").strip() != label:
            raise SystemExit(f"{ws.title}!A{r} is {ws[f'A{r}'].value!r}, expected «{label}» — not the form this module knows")
    edits = []
    for year in YEARS:
        f, col = figures[year], m.FORM_YEAR_COLS[year]
        for key, row in TYPED.items():
            cell, before = ws[f"{col}{row}"], ws[f"{col}{row}"].value
            cell.value = int(f[key]) if f[key] == f[key].to_integral_value() else float(f[key])
            cell.number_format = ws[f"{BASE_COL}{row}"].number_format  # the placeholder columns had «0» where 2027 has «0.0»
            edits.append(f"{col}{row}: {before} -> {cell.value}")
        for row, formula in DERIVED.items():
            cell, before = ws[f"{col}{row}"], ws[f"{col}{row}"].value
            cell.value = formula(col)
            cell.number_format = ws[f"{BASE_COL}{row}"].number_format
            edits.append(f"{col}{row}: {before} -> {cell.value}")
        if headcount is not None:
            cell, before = ws[f"{col}55"], ws[f"{col}55"].value
            cell.value = int(headcount[year])
            cell.number_format = ws[f"{BASE_COL}55"].number_format
            edits.append(f"{col}55: {before} -> {cell.value}")
    if fix_2027:
        right = int(figures[2027]["livestock"])
        if ws["F51"].value != right:
            edits.append(f"F51: {ws['F51'].value} -> {right}")
            ws["F51"] = right
    return edits


def build(src: Path, out: Path, figures: dict[int, dict], headcount: dict[int, m.Decimal] | None = None, fix_2027: bool = False) -> list[str]:
    wb = load_workbook(src)
    edits = fill(wb[m.FORM_SHEET], figures, headcount, fix_2027)
    wb.calculation.fullCalcOnLoad = True
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)
    return edits
