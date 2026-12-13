"""Carry the hand edits of the branch over the rebuilt model.

The branch edits the delivered main workbook by hand (the signature lines, the legacy tail of a sheet) and returns it; the
builder knows nothing about those cells and would overwrite them at the next build. The script compares the returned file
with the workbook that had been delivered and copies everything that differs into the freshly built model:
  * a cell — the value and the style (a formula counts as unchanged when it differs from the delivered one by the spelling
    Excel gives it at saving: the quotes around a sheet name, «3791.0» against «3791», the doubled «==»);
  * the height and the visibility of a row (the heights Excel re-counts at saving — 46,0 against 45,95 — and the ones it
    writes for the rows without a height of their own are not changes), the merged ranges, the print area of such a sheet;
  * in a sheet whose merged ranges moved (a block of rows was cut and inserted) the styles of all the cells of the edited
    rows follow the returned file — a moved table takes its borders along.
The fonts and the column widths the spelling of which Excel changes at saving, and the view settings (the frozen pane the
branch moves while working) are not carried.

usage: python -I scripts/branch_edits.py <delivered.xlsx> <returned.xlsx> <built.xlsx> [report.txt]
       python -I scripts/branch_edits.py <delivered.xlsx> <returned.xlsx>                    (the report only, nothing changes)
"""
import re
import sys
from copy import copy
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.utils import range_boundaries

sys.stdout.reconfigure(encoding="utf-8")
LISTED = 60  # the cells listed for a sheet in the report
HEIGHT_TOLERANCE = 0.5  # a row height in points: Excel stores 45,95 where openpyxl had written 46
QUOTES = re.compile(r"'((?!\d)[^\s']+)'!")  # the quotes Excel drops: a name without spaces that does not start with a digit
TAIL_ZERO = re.compile(r"(?<![\d.])(\d+)\.0(?!\d)")


def spell(formula: str) -> str:
    """A formula as Excel stores it: without the quotes it does not need, without the «.0» of a whole number, without a doubled «==»."""
    return TAIL_ZERO.sub(r"\1", QUOTES.sub(r"\1!", formula)).replace("==", "=")


def same_value(a, b) -> bool:
    if isinstance(a, str) and isinstance(b, str) and a.startswith("=") and b.startswith("="):
        return spell(a) == spell(b)
    return a == b


def _row(ws, r):
    d = ws.row_dimensions[r]
    return d.height, d.hidden


def moved_block(delivered: set, returned: set) -> bool:
    """A merged range of the delivered sheet stands on other rows in the returned one (the same columns, other row numbers):
    a block of rows was cut out and inserted. A range merged by hand on an empty place is not a moved block."""
    def spans(ranges):
        return {(min_col, max_col): (min_row, max_row) for min_col, min_row, max_col, max_row in map(range_boundaries, ranges)}
    a, b = spans(delivered), spans(returned)
    return any(span in b and b[span] != rows for span, rows in a.items())


def same_row(a, b) -> bool:
    """Two heights of one row: the same when the branch did not touch the row — Excel fits the rows without a height of their
    own to their text at saving (None against 28,5) and re-counts the written ones by half a point (46,0 against 45,95)."""
    (ha, xa), (hb, xb) = a, b
    if xa != xb:
        return False
    if ha is None or hb is None:
        return True
    return abs(ha - hb) <= HEIGHT_TOLERANCE


def compare(delivered, returned):
    """{sheet: {"cells": [(coordinate, delivered, returned)], "styled": [coordinate], "rows": [r], "unmerge": [...],
    "merge": [...], "print_area": str | None, "moved": bool}} — everything the branch changed; the sheets without changes
    are left out. `cells` are the changed values; `styled` — the other cells of the edited rows that take the style of the
    returned file when the merged ranges of the sheet moved (a block of rows was cut out and inserted)."""
    out = {}
    for name in delivered.sheetnames:
        if name not in returned.sheetnames:
            continue
        a, b = delivered[name], returned[name]
        cells = [c.coordinate for row in b.iter_rows() for c in row
                 if c.value is not None and not same_value(a[c.coordinate].value, c.value)]
        cells += [c.coordinate for row in a.iter_rows() for c in row
                  if c.value is not None and b[c.coordinate].value is None]
        rows = [r for r in range(1, max(a.max_row, b.max_row) + 1) if not same_row(_row(a, r), _row(b, r))]
        ma, mb = {str(m) for m in a.merged_cells.ranges}, {str(m) for m in b.merged_cells.ranges}
        area = str(b.print_area) if str(a.print_area) != str(b.print_area) else None
        styled = []
        moved = moved_block(ma, mb) and bool(cells)
        if moved:  # the block moved: its borders and fonts went with its rows, not with their values
            first, last = min(a[x].row for x in cells), max(a[x].row for x in cells)
            rows = sorted(set(rows) | set(range(first, last + 1)))
            styled = [c.coordinate for row in b.iter_rows(min_row=first, max_row=last) for c in row
                      if c.coordinate not in cells and (c.has_style or a[c.coordinate].has_style)]
        if not (cells or styled or rows or ma != mb or area):
            continue
        out[name] = {"cells": [(x, a[x].value, b[x].value) for x in cells], "styled": styled, "rows": rows,
                     "unmerge": sorted(ma - mb), "merge": sorted(mb - ma), "print_area": area, "moved": moved}
    return out


def take_style(cell, source):
    """The style of `source` (another workbook): by its parts — the style ids are internal to a workbook."""
    for part in ("font", "fill", "border", "alignment", "protection"):
        setattr(cell, part, copy(getattr(source, part)))
    cell.number_format = source.number_format


def apply(target, returned, changes) -> int:
    """The changes on the sheets of `target`; returns the number of the sheets touched. The merged ranges go first: a freed
    cell takes its value, a cell that got under a new merge is written by its top-left corner."""
    for name, ch in changes.items():
        ws, src = target[name], returned[name]
        for m in ch["unmerge"]:
            ws.unmerge_cells(m)
        for m in ch["merge"]:
            ws.merge_cells(m)
        for coord, _, _ in ch["cells"]:
            if not isinstance(ws[coord], MergedCell):
                ws[coord].value = src[coord].value
        for coord in [x for x, _, _ in ch["cells"]] + ch["styled"]:
            if not isinstance(ws[coord], MergedCell):  # also the cells the branch left without a style: they lose the old one
                take_style(ws[coord], src[coord])
        for r in ch["rows"]:
            ws.row_dimensions[r].height, ws.row_dimensions[r].hidden = _row(src, r)
        if ch["print_area"]:
            ws.print_area = ch["print_area"]
    return len(changes)


def report(changes) -> str:
    shown = lambda v: "—" if v is None else (str(v)[:60] + "…" if len(str(v)) > 60 else str(v))  # noqa: E731
    lines = [f"ручные правки филиала: листов {len(changes)}, изменённых ячеек {sum(len(ch['cells']) for ch in changes.values())}, "
             f"ячеек с перенесённым оформлением {sum(len(ch['styled']) for ch in changes.values())}"]
    for name, ch in changes.items():
        lines.append(f"== {name}: изменённых ячеек {len(ch['cells'])}, строк {len(ch['rows'])} {ch['rows'][:12]}, объединения "
                     f"−{len(ch['unmerge'])} +{len(ch['merge'])}"
                     + (f", блок строк перенесён (оформление {len(ch['styled'])} ячеек)" if ch["moved"] else "")
                     + (f", область печати → {ch['print_area']}" if ch["print_area"] else ""))
        for coord, old, new in ch["cells"][:LISTED]:
            lines.append(f"   {coord}: {shown(old)} → {shown(new)}")
        if len(ch["cells"]) > LISTED:
            lines.append(f"   … ещё {len(ch['cells']) - LISTED}")
    return "\n".join(lines)


def main() -> None:
    delivered_path, returned_path, rest = sys.argv[1], sys.argv[2], sys.argv[3:]
    delivered, returned = load_workbook(delivered_path), load_workbook(returned_path)
    changes = compare(delivered, returned)
    text = report(changes)
    if rest:
        target_path = Path(rest[0])
        target = load_workbook(target_path)
        missing = [name for name in changes if name not in target.sheetnames]
        if missing:
            sys.exit(f"the built model has no sheets {missing} the branch edited")
        apply(target, returned, changes)
        target.save(target_path)
        text = f"перенесено в {target_path.name}\n" + text
        if len(rest) > 1:
            Path(rest[1]).write_text(text, encoding="utf-8")
    print(text)


if __name__ == "__main__":
    main()
