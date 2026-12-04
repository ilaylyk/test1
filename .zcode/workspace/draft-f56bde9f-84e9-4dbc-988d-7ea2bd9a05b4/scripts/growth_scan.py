"""List the growth columns of every sheet: the header cells speaking of a growth rate and the values under them.

usage: growth_scan.py <recalc.xlsx> <out.txt> [min_row_label_sheet]
"""
import re
import sys
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

sys.stdout.reconfigure(encoding="utf-8")
KEYS = ("темп", "рост", "к 2026", "к факт", "к предыд", "динамик")
wb = load_workbook(sys.argv[1], data_only=True)
wf = load_workbook(sys.argv[1], data_only=False)
lines = []
for ws in wb.worksheets:
    if ws.sheet_state != "visible":
        continue
    found = []
    for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 12)):
        for c in row:
            v = c.value
            if isinstance(v, str) and len(v) < 60:
                low = v.lower().strip()
                if any(k in low for k in KEYS):
                    found.append((c.coordinate, low))
    if not found:
        continue
    lines.append(f"=== [{ws.title}] dim={ws.dimensions} n={len(found)}")
    for coord, text in found:
        col = re.sub(r"\d+", "", coord)
        r0 = int(re.sub(r"\D+", "", coord))
        vals = []
        for r in range(r0 + 1, min(ws.max_row, r0 + 120) + 1):
            v = ws[f"{col}{r}"].value
            f = wf[ws.title][f"{col}{r}"].value
            if isinstance(v, (int, float)) and abs(v) < 10000 or v == "х":
                lab = ws[f"B{r}"].value or ws[f"C{r}"].value or ws[f"A{r}"].value
                vals.append(f"    {col}{r}={v}  [{str(lab)[:70] if lab is not None else ''}]  {{{str(f)[:60]}}}")
        lines.append(f"  {coord}: {text!r}")
        lines.extend(vals[:60])
Path(sys.argv[2]).write_text("\n".join(lines), encoding="utf-8")
print(len(lines))
