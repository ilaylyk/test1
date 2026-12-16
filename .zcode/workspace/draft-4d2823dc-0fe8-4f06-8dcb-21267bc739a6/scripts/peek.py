"""Print the formulas and the values of a few cells of a workbook (to look at a problem by hand).

usage: python -I peek.py <file.xlsx> <sheet>!<cell>[,<cell>...] ...
"""
import sys

from openpyxl import load_workbook

sys.stdout.reconfigure(encoding="utf-8")


def main():
    path, groups = sys.argv[1], sys.argv[2:]
    wf, wv = load_workbook(path), load_workbook(path, data_only=True)
    print(path, "sheets:", len(wf.sheetnames))
    for group in groups:
        sheet, cells = group.split("!")
        sheet = sheet.strip("'")
        for cell in cells.split(","):
            print(f"  {sheet}!{cell}: {wf[sheet][cell].value!r} -> {wv[sheet][cell].value!r}")


if __name__ == "__main__":
    main()
