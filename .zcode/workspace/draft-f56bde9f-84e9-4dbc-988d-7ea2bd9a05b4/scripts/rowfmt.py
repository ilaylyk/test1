"""Row-wise dump of formulas/cached values in a column range: rowfmt.py <xlsx> <sheet> <r1> <r2> <out.txt> [c1] [c2]"""
import sys
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter, column_index_from_string

sys.stdout.reconfigure(encoding="utf-8")
path, sheet, r1, r2, out = sys.argv[1:6]
c1 = sys.argv[6] if len(sys.argv) > 6 else "A"
c2 = sys.argv[7] if len(sys.argv) > 7 else "AC"
wb = load_workbook(path)
ws = wb[sheet]
wsv = load_workbook(path, data_only=True)[sheet]
lines = [f"[{sheet}]"]
for r in range(int(r1), int(r2) + 1):
    parts = []
    for ci in range(column_index_from_string(c1), column_index_from_string(c2) + 1):
        c = ws.cell(row=r, column=ci)
        if c.value is not None:
            v = wsv.cell(row=r, column=ci).value
            s = f"{c.coordinate}={str(c.value)[:60]}"
            if isinstance(c.value, str) and c.value.startswith("="):
                s += f"->{v}"
            fmt = c.number_format
            if fmt != "General":
                s += f"[{fmt}]"
            parts.append(s)
    if parts:
        lines.append(f"r{r} ({ws.row_dimensions[r].hidden and 'hidden' or 'vis'}): " + " | ".join(parts))
Path(out).write_text("\n".join(lines), encoding="utf-8")
print(len(lines))
