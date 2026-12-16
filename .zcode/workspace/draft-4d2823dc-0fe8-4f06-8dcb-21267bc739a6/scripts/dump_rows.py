"""Print rows r1..r2 of the first sheet of a workbook, columns A..Q, with formulas and cached values.

usage: python -I dump_rows.py <file.xlsx> <r1> <r2> [last_col_letter]
"""
import sys

from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string

sys.stdout.reconfigure(encoding="utf-8")


def main():
    path, r1, r2 = sys.argv[1], int(sys.argv[2]), int(sys.argv[3])
    last = column_index_from_string(sys.argv[4] if len(sys.argv) > 4 else "Q")
    wf, wv = load_workbook(path), load_workbook(path, data_only=True)
    sf, sv = wf.worksheets[0], wv.worksheets[0]
    print(f"sheet {sf.title!r} dims={sf.dimensions}")
    for r in range(r1, r2 + 1):
        name = str(sf[f"A{r}"].value or "").replace("\n", " ").strip()[:70]
        unit = sf[f"B{r}"].value
        cells = []
        for ci in range(3, last + 1):
            cf = sf.cell(row=r, column=ci)
            cv = sv.cell(row=r, column=ci).value
            if cf.value is None and cv is None:
                continue
            v = cf.value
            if isinstance(v, str) and v.startswith("="):
                cells.append(f"{cf.coordinate}={cv:.6g} [{v}]" if isinstance(cv, (int, float)) else f"{cf.coordinate}={v}")
            elif isinstance(v, float):
                cells.append(f"{cf.coordinate}={v:.6g}")
            else:
                cells.append(f"{cf.coordinate}={v}")
        print(f"r{r} {name!r} ({unit}): " + " | ".join(cells))


if __name__ == "__main__":
    main()
