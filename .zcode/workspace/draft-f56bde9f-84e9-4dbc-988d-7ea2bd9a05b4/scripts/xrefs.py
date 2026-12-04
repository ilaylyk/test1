"""List formulas of a workbook that reference the given sheets from other sheets: xrefs.py <xlsx> <out.txt> <sheet>[,<sheet>...]"""
import sys
from pathlib import Path

from openpyxl import load_workbook

sys.stdout.reconfigure(encoding="utf-8")
names = sys.argv[3].split(",")
wb = load_workbook(sys.argv[1])
lines = []
for ws in wb.worksheets:
    if ws.title in names:
        continue
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("=") and any(n.lower() in c.value.lower() for n in names):
                lines.append(f"[{ws.title}] state={ws.sheet_state} {c.coordinate}: {c.value}")
Path(sys.argv[2]).write_text("\n".join(lines), encoding="utf-8")
print(len(lines))
