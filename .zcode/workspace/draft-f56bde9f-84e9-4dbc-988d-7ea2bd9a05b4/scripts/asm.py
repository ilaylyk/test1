"""Print assumption values: asm.py <recalc.xlsx> <registry.json> [key prefix ...]"""
import json
import sys

from openpyxl import load_workbook

sys.stdout.reconfigure(encoding="utf-8")
wb = load_workbook(sys.argv[1], data_only=True)
reg = json.loads(open(sys.argv[2], encoding="utf-8").read())
ws = wb["К_ДОПУЩЕНИЯ 2027"]
prefixes = sys.argv[3:]
for key, row in reg["asm"].items():
    if prefixes and not any(key.startswith(p) for p in prefixes):
        continue
    vals = [ws.cell(row=row, column=c).value for c in range(2, 17)]
    label, vals = str(vals[0])[:58], vals[1:]
    while vals and vals[-1] is None:
        vals.pop()
    print(f"{key:<18} r{row:<4} {label:<60} " + " ".join(f"{v:.4g}" if isinstance(v, float) else str(v) for v in vals))
