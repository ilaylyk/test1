"""List formula cells containing a text: refs.py <xlsx> <needle> [needle ...] (full-width formulas, grouped by sheet)"""
import sys
from collections import defaultdict
from pathlib import Path

from openpyxl import load_workbook

sys.stdout.reconfigure(encoding="utf-8")
wb = load_workbook(sys.argv[1])
out = sys.argv[2] if sys.argv[2].endswith(".txt") else None
needles = sys.argv[3:] if out else sys.argv[2:]
found = defaultdict(list)
for ws in wb.worksheets:
    if ws.sheet_state != "visible" and not any(n.startswith("hidden:") for n in needles):
        continue
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("=") and any(n.removeprefix("hidden:") in c.value for n in needles):
                found[ws.title].append(f"{c.coordinate}: {c.value}")
lines = [f"{sheet} ({len(items)})\n  " + "\n  ".join(items) for sheet, items in found.items()]
text = "\n".join(lines) if lines else "no references"
print(text if out else text[:6000])
if out:
    Path(out).write_text(text, encoding="utf-8")
