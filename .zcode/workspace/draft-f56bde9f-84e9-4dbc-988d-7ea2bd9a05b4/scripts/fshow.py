"""Show stored formulas of cells: fshow.py <xlsx> <sheet> <addr>..."""
import sys
from openpyxl import load_workbook

sys.stdout.reconfigure(encoding="utf-8")
wb = load_workbook(sys.argv[1])
ws = wb[sys.argv[2]]
for addr in sys.argv[3:]:
    print(addr, repr(ws[addr].value), ws[addr].number_format, type(ws[addr]).__name__)
