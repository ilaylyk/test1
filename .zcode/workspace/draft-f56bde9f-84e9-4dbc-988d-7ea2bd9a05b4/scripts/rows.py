"""Print rows of a sheet matching a label in a column: rows.py <xlsx> <out.txt> <Sheet> <label-column>=<label> [first-last row range]"""
import sys
from pathlib import Path

from openpyxl import load_workbook

sys.stdout.reconfigure(encoding="utf-8")
wb = load_workbook(sys.argv[1], data_only=True)
ws = wb[sys.argv[3]]
col, label = sys.argv[4].split("=", 1)
lo, hi = (int(x) for x in sys.argv[5].split("-")) if len(sys.argv) > 5 else (1, ws.max_row)
title = None
lines = []
for r in range(lo, hi + 1):
    a = ws[f"A{r}"].value
    if isinstance(a, str) and a.strip().startswith(("18", "Таблица")):
        title = f"{a.strip()} | {ws[f'B{r + 1}'].value}"
    v = ws[f"{col}{r}"].value
    if v == label or (isinstance(v, str) and v.strip() == label):
        vals = " ".join(f"{c}={ws[f'{c}{r}'].value}" for c in "BCDEFGHIJKLMNOPQRSTUVWXYZ" if ws[f"{c}{r}"].value is not None)
        lines.append(f"r{r} [{title}] {vals}")
    if isinstance(a, str) and a.strip() == label:
        vals = " ".join(f"{c}={ws[f'{c}{r}'].value}" for c in "BCDEFGHIJKLMNOPQRSTUVWXYZ" if ws[f"{c}{r}"].value is not None)
        lines.append(f"r{r} [{title}] {vals}")
Path(sys.argv[2]).write_text("\n".join(lines), encoding="utf-8")
print(len(lines))
