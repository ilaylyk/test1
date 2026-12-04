"""Shared helpers for the business-plan builder."""
import re
from copy import copy

from openpyxl.cell.cell import MergedCell
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import column_index_from_string, get_column_letter

MONTHS_RU = ["январь", "февраль", "март", "апрель", "май", "июнь",
             "июль", "август", "сентябрь", "октябрь", "ноябрь", "декабрь"]
MONTHS_SHORT = ["янв", "фев", "мар", "апр", "май", "июн", "июл", "авг", "сен", "окт", "ноя", "дек"]

# Calculator sheets (hidden copies) and their column layout:
# month columns C,D,F,H,J,L,N,P,R,T,V,X ; cumulative E,G,I,K,M,O,Q,S,U,W,Y
CALC_REV = "ВЫРУЧКА 2027"
CALC_COST = "СЕБЕСТОИМОСТЬ 2027"
CALC_PROFIT = "ПРИБЫЛЬ ОТ РЕАЛИЗАЦИИ 2027"
CALC_MONTH_COL = ["C", "D", "F", "H", "J", "L", "N", "P", "R", "T", "V", "X"]
CALC_CUM_COL = ["E", "G", "I", "K", "M", "O", "Q", "S", "U", "W", "Y"]
CALC_TOTAL_COL = "Y"

FACT = "К_ФАКТ 2026"
ASM = "К_ДОПУЩЕНИЯ 2027"
COST = "К_ЗАТРАТЫ 2027"

THIN = Side(style="thin", color="FF000000")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
HEAD_FILL = PatternFill("solid", fgColor="FFDDEBF7")
INPUT_FILL = PatternFill("solid", fgColor="FFFFF2CC")
TOTAL_FILL = PatternFill("solid", fgColor="FFEDEDED")


def q(name: str) -> str:
    """Quote a sheet name for use in a formula."""
    return "'" + name.replace("'", "''") + "'"


def ref(sheet: str, addr: str, absolute: bool = False) -> str:
    """Reference another sheet's cell: =ref('СЕБЕСТ ТОВАРНОЙ 7.4','I8', True) -> 'СЕБЕСТ ТОВАРНОЙ 7.4'!$I$8."""
    if absolute:
        col = "".join(ch for ch in addr if ch.isalpha())
        row = "".join(ch for ch in addr if ch.isdigit())
        addr = f"${col}${row}"
    return f"{q(sheet)}!{addr}"


def col_shift(col: str, shift: int) -> str:
    return get_column_letter(column_index_from_string(col) + shift)


def rng_sum(sheet: str, col: str, r1: int, r2: int) -> str:
    return f"SUM({q(sheet)}!{col}{r1}:{col}{r2})"


def freeze_refs(wb, cached, sheets, rebuilt) -> tuple[list, list]:
    """In the sheets `sheets` (kept from the source, not rebuilt) replace the formulas referencing a rebuilt sheet by the values
    cached in the source workbook `cached` (loaded with data_only): their figures stay as they were calculated in the source.
    Returns (the frozen cells, the cells of which the source has no cached value — their formulas are left)."""
    frozen, left = [], []
    for title in sheets:
        ws = wb[title]
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if isinstance(v, str) and v.startswith("=") and any(q(n) + "!" in v or n + "!" in v for n in rebuilt):
                    val = cached[title][c.coordinate].value
                    if val is None:
                        left.append(f"{title}!{c.coordinate}")
                        continue
                    c.value = val
                    frozen.append(f"{title}!{c.coordinate}")
    return frozen, left


EXT_REF = re.compile(r"\[(\d+)\]")


def freeze_external(wb, cached, sheets) -> list:
    """In the sheets `sheets` (hidden legacy sheets kept from the source) replace the formulas referring to other workbooks by
    the values cached in the source `cached` (loaded with data_only): a link to a file that is not delivered is not needed."""
    frozen = []
    for title in sheets:
        ws = wb[title]
        for row in ws.iter_rows():
            for c in row:
                val = cached[title][c.coordinate].value
                if (isinstance(c.value, str) and c.value.startswith("=") and EXT_REF.search(c.value)
                        and val is not None and not (isinstance(val, str) and val.startswith("#"))):
                    c.value = val
                    frozen.append(f"{title}!{c.coordinate}")
    return frozen


def external_cells(wb) -> list:
    """The formulas still referring to other workbooks: «Sheet!A1 = the formula»."""
    return [f"{ws.title}!{c.coordinate} = {c.value}" for ws in wb.worksheets for row in ws.iter_rows() for c in row
            if isinstance(c.value, str) and c.value.startswith("=") and EXT_REF.search(c.value)]


def drop_unused_links(wb) -> list:
    """Forget the links to other workbooks that no formula uses any more — the trailing ones only, so that the numbers of the
    others in the formulas do not change. Returns the dropped targets."""
    used = {int(n) for item in external_cells(wb) for n in EXT_REF.findall(item.split(" = ", 1)[1])}
    links, dropped = wb._external_links, []
    while links and len(links) not in used:
        dropped.append(links.pop().file_link.Target)
    return dropped


class Grid:
    """Thin wrapper over a worksheet for writing formula/value blocks while keeping styles."""

    def __init__(self, ws):
        self.ws = ws

    def clear(self, r1: int, c1: str, r2: int, c2: str) -> None:
        i1, i2 = column_index_from_string(c1), column_index_from_string(c2)
        for r in range(r1, r2 + 1):
            for c in range(i1, i2 + 1):
                self.ws.cell(row=r, column=c).value = None

    def put(self, addr: str, value, fmt: str | None = None, style_from: str | None = None):
        cell = self.ws[addr]
        if style_from:
            cell._style = copy(self.ws[style_from]._style)
        cell.value = value
        if fmt:
            cell.number_format = fmt
        return cell

    def f(self, addr: str, formula: str, fmt: str | None = None, style_from: str | None = None):
        if not formula.startswith("="):
            formula = "=" + formula
        return self.put(addr, formula, fmt, style_from)

    def v(self, addr: str, value, fmt: str | None = None, style_from: str | None = None):
        return self.put(addr, value, fmt, style_from)

    def t(self, addr: str, text, style_from: str | None = None):
        return self.put(addr, text, None, style_from)

    def copy_style(self, src: str, dst: str) -> None:
        self.ws[dst]._style = copy(self.ws[src]._style)

    def set_width(self, col: str, width: float) -> None:
        self.ws.column_dimensions[col].width = width


def new_sheet(wb, title: str, tab_color: str = "FF70AD47", hidden: bool = True):
    """Create a helper sheet with a base look (Times New Roman 11)."""
    if title in wb.sheetnames:
        del wb[title]
    ws = wb.create_sheet(title)
    ws.sheet_properties.tabColor = tab_color
    ws.sheet_state = "hidden" if hidden else "visible"
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 4
    ws.column_dimensions["B"].width = 52
    for col in "CDEFGHIJKLMNOPQRSTUVWXYZ":
        ws.column_dimensions[col].width = 13
    return ws


def style_header(ws, addr: str, fill: str = "FFDDEBF7", size: int = 10, bold: bool = True, wrap: bool = True):
    c = ws[addr]
    c.font = Font(name="Times New Roman", size=size, bold=bold)
    c.fill = PatternFill("solid", fgColor=fill)
    c.border = BORDER
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=wrap)


def style_cell(ws, addr: str, fmt: str | None = None, bold: bool = False, fill: str | None = None,
               align: str | None = "center", size: int = 10):
    c = ws[addr]
    c.font = Font(name="Times New Roman", size=size, bold=bold)
    c.border = BORDER
    if fill:
        c.fill = PatternFill("solid", fgColor=fill)
    c.alignment = Alignment(horizontal=align, vertical="center", wrap_text=(align == "left"))
    if fmt:
        c.number_format = fmt


# signatories per the technical spec (names as on the approval sheet of the BP file)
SIGNATORIES = {
    "director": ("Директор филиала", "А.В. Дюрдь"),
    "economist": ("Ведущий экономист", "А.С. Подберезский"),
    "zootechnician": ("Главный зоотехник", "И.И. Мазуркевич"),
    "agronomist": ("Главный агроном", "С.В. Иваницкий"),
}


def sign_block(ws, row: int, roles=("director", "economist"), line_col: str = "J", label_col: str = "B") -> int:
    """Signature lines `role | ______ | name`; returns the first free row."""
    name_col = col_shift(line_col, 1)
    for i, role in enumerate(roles):
        r = row + 2 * i
        title, name = SIGNATORIES[role]
        for col, text in ((label_col, title), (line_col, "_____________________"), (name_col, name)):
            c = ws[f"{col}{r}"]
            if isinstance(c, MergedCell):
                raise ValueError(f"{ws.title}!{col}{r} is inside a merged range")
            c.value = text
            c.font = Font(name="Times New Roman", size=11)
        ws.row_dimensions[r].hidden = False
    return row + 2 * len(roles)
