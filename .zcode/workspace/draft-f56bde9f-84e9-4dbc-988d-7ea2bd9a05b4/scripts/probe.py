"""Print cached values of the given cells: probe.py <xlsx> <sheet> <addr> [<addr> ...] (output is written to stdout as UTF-8)."""
import sys
from openpyxl import load_workbook

sys.stdout.reconfigure(encoding="utf-8")
wb = load_workbook(sys.argv[1], data_only=True)
ws = wb[sys.argv[2]]
for addr in sys.argv[3:]:
    rng = ws[addr]
    cells = [c for row in rng for c in row] if isinstance(rng, tuple) else [rng]
    print(addr, [round(c.value, 3) if isinstance(c.value, (int, float)) else c.value for c in cells])
