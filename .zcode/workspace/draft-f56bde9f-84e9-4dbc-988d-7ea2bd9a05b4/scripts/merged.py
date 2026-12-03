"""List merged ranges intersecting given rows: mg.py <xlsx> Sheet r1 r2"""
import sys
from openpyxl import load_workbook
sys.stdout.reconfigure(encoding="utf-8")
wb = load_workbook(sys.argv[1])
for spec in sys.argv[2:]:
    sheet, r1, r2 = spec.split("|")
    ws = wb[sheet]
    for m in sorted(ws.merged_cells.ranges, key=lambda m: (m.min_row, m.min_col)):
        if m.min_row <= int(r2) and m.max_row >= int(r1):
            print(sheet[:12], m, repr(ws.cell(m.min_row, m.min_col).value)[:50])
