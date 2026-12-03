"""Dump several rectangles with one workbook load: multi.py <xlsx> <out.txt> <width> Sheet!A1:B2 [Sheet!A1:B2 ...]
Optional last argument: find=<text> lists cells containing the text (case-insensitive) in all sheets."""
import sys
from pathlib import Path

from openpyxl import load_workbook

sys.stdout.reconfigure(encoding="utf-8")
path, out, width = sys.argv[1], sys.argv[2], int(sys.argv[3])
ranges, needle = [], None
for arg in sys.argv[4:]:
    if arg.startswith("find="):
        needle = arg[5:].lower()
    else:
        ranges.append(arg)
wb = load_workbook(path)
wsv = load_workbook(path, data_only=True)
lines = []
for arg in ranges:
    sheet, rng = arg.split("!", 1)
    ws, vals = wb[sheet], wsv[sheet]
    lines.append(f"=== [{sheet}] {rng}")
    for row in ws[rng]:
        for c in row:
            if c.value is not None:
                s = f"{c.coordinate}: {str(c.value)[:width]}"
                if isinstance(c.value, str) and c.value.startswith("="):
                    s += f" => {str(vals[c.coordinate].value)[:24]}"
                lines.append(s)
if needle:
    lines.append(f"=== find: {needle}")
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and needle in c.value.lower():
                    lines.append(f"{ws.title}!{c.coordinate}: {c.value[:120]}")
Path(out).write_text("\n".join(lines), encoding="utf-8")
print(len(lines))
