"""Dump every sheet of a workbook into separate text files (values + formulas).

Usage: dump_all.py <xlsx> <out_dir>
"""
import os
import sys

from openpyxl import load_workbook

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from dump_sheet import dump_sheet  # noqa: E402


def main() -> None:
    sys.stdout.reconfigure(encoding="utf-8")
    xlsx, out_dir = sys.argv[1], sys.argv[2]
    os.makedirs(out_dir, exist_ok=True)
    wb = load_workbook(xlsx, data_only=False)
    wbv = load_workbook(xlsx, data_only=True)
    for idx, ws in enumerate(wb.worksheets):
        safe = "".join(ch if ch.isalnum() or ch in ".-" else "_" for ch in ws.title)[:60]
        path = os.path.join(out_dir, f"{idx:02d}_{safe}.txt")
        with open(path, "w", encoding="utf-8") as out:
            dump_sheet(ws, wbv, out, ws.max_column, ws.max_row)
        print(idx, ws.title, "->", os.path.basename(path))


if __name__ == "__main__":
    main()
