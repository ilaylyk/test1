"""Dump sheet contents (values and formulas) to a readable text file.

Usage: dump_sheet.py <xlsx> <out_txt> [--sheets a,b,c|ALL] [--max-col N] [--max-row N]
Each non-empty cell is printed as `A1=value` plus `{formula}` when it holds a formula.
Cached values come from a second data_only load of the same workbook.
"""
import argparse
import sys

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter


def fmt(v) -> str:
    if v is None:
        return ""
    if isinstance(v, float):
        if v != v or v in (float("inf"), float("-inf")):
            return repr(v)
        s = f"{v:.6g}"
        return s
    s = str(v).replace("\n", "⏎")
    return s[:200]


def dump_sheet(ws, wsv, out, max_col, max_row) -> None:
    wsv_sheet = wsv[ws.title]
    out.write(f"\n######## [{ws.title}] state={ws.sheet_state} dim={ws.dimensions}\n")
    hidden_rows = {r for r, d in ws.row_dimensions.items() if d.hidden}
    hidden_cols = {c for c, d in ws.column_dimensions.items() if d.hidden}
    for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, max_row), max_col=min(ws.max_column, max_col)):
        cells = []
        for c in row:
            if c.value is None:
                continue
            v = wsv_sheet[c.coordinate].value
            col_letter = get_column_letter(c.column)
            if isinstance(c.value, str) and c.value.startswith("="):
                cells.append(f"{c.coordinate}{{{c.value}}}={fmt(v)}")
            else:
                cells.append(f"{c.coordinate}={fmt(c.value)}")
        if cells:
            hid = " H" if row[0].row in hidden_rows else ""
            out.write(f"r{row[0].row}{hid}: " + " | ".join(cells) + "\n")
    if hidden_cols:
        out.write("hidden_cols=" + ",".join(sorted(hidden_cols)) + "\n")


def main() -> None:
    sys.stdout.reconfigure(encoding="utf-8")
    ap = argparse.ArgumentParser()
    ap.add_argument("xlsx")
    ap.add_argument("out")
    ap.add_argument("--sheets", default="ALL")
    ap.add_argument("--max-col", type=int, default=60)
    ap.add_argument("--max-row", type=int, default=100000)
    a = ap.parse_args()
    wb = load_workbook(a.xlsx, data_only=False)
    wbv = load_workbook(a.xlsx, data_only=True)
    names = wb.sheetnames if a.sheets == "ALL" else a.sheets.split(",")
    with open(a.out, "w", encoding="utf-8") as out:
        for name in names:
            dump_sheet(wb[name], wbv, out, a.max_col, a.max_row)


if __name__ == "__main__":
    main()
