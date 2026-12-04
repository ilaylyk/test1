"""Compare cached values of the cells that reference rebuilt sheets: xref_values.py <source.xlsx> <built.xlsx> <xrefs.txt> <out.txt>"""
import re
import sys
from pathlib import Path

from openpyxl import load_workbook

sys.stdout.reconfigure(encoding="utf-8")
src, built = load_workbook(sys.argv[1], data_only=True), load_workbook(sys.argv[2], data_only=True)
lines, changed = [], 0
for rec in Path(sys.argv[3]).read_text(encoding="utf-8").splitlines():
    m = re.match(r"\[(.+?)\] state=(\w+) ([A-Z]+\d+): (.*)", rec)
    name, cell = m.group(1), m.group(3)
    a, b = src[name][cell].value, built[name][cell].value
    same = (a == b) or (isinstance(a, (int, float)) and isinstance(b, (int, float)) and abs(a - b) <= 0.01)
    tab = built[name].sheet_properties.tabColor
    tab = str(tab.rgb) if tab is not None else "-"
    changed += 0 if same else 1
    lines.append(f"{'same  ' if same else 'CHANGED'} [{name}] tab={tab} {cell}: {a!r} -> {b!r}")
lines.append(f"\nchanged: {changed} of {len(lines)}")
Path(sys.argv[4]).write_text("\n".join(lines), encoding="utf-8")
print(changed)
