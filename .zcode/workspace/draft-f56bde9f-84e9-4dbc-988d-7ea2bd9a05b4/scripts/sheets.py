"""List sheets: sheets.py <xlsx> <out.txt>"""
import sys
from pathlib import Path
from openpyxl import load_workbook

sys.stdout.reconfigure(encoding="utf-8")
wb = load_workbook(sys.argv[1])
lines = []
for i, ws in enumerate(wb.worksheets):
    tab = ws.sheet_properties.tabColor.rgb if ws.sheet_properties.tabColor else "-"
    lines.append(f"{i:2d} {ws.sheet_state:7s} {tab} {ws.dimensions:12s} {ws.title}")
Path(sys.argv[2]).write_text("\n".join(lines), encoding="utf-8")
print(len(lines))
