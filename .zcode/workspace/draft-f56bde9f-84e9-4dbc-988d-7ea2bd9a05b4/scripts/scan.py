"""Scan a sheet for non-empty labels in given columns and totals of numeric columns: scan.py <xlsx> <out.txt> <Sheet> <label-cols> <num-col> [max rows]"""
import sys
from pathlib import Path

from openpyxl import load_workbook

sys.stdout.reconfigure(encoding="utf-8")
wb = load_workbook(sys.argv[1], data_only=True)
ws = wb[sys.argv[3]]
label_cols, num_col = sys.argv[4].split(","), sys.argv[5]
limit = int(sys.argv[6]) if len(sys.argv) > 6 else ws.max_row
total, lines = 0.0, []
for r in range(1, min(limit, ws.max_row) + 1):
    labels = [f"{c}={str(ws[f'{c}{r}'].value)[:70]}" for c in label_cols if ws[f"{c}{r}"].value is not None]
    v = ws[f"{num_col}{r}"].value
    if isinstance(v, (int, float)):
        total += v
    if labels:
        lines.append(f"r{r} {' | '.join(labels)} {'| ' + str(round(v, 2)) if isinstance(v, (int, float)) else ''}")
lines.append(f"SUM({num_col}) = {total:.2f}")
Path(sys.argv[2]).write_text("\n".join(lines), encoding="utf-8")
print(len(lines))
