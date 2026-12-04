"""Dump the justification sheet block by block (for review; the console garbles Cyrillic, so the output goes to a file).

Usage: just_dump.py <recalc.xlsx> <registry.json> <out.txt> [block key | block index ...]
Without keys: every block except the registry; `registry` prints the registry block.
"""
import json
import sys
from pathlib import Path

from openpyxl import load_workbook

sys.stdout.reconfigure(encoding="utf-8")
wb = load_workbook(sys.argv[1], data_only=True)
reg = json.loads(Path(sys.argv[2]).read_text(encoding="utf-8"))["just"]
ws = wb[reg["sheet"]]
out = []
for i, b in enumerate(reg["blocks"]):
    if len(sys.argv) > 4 and str(i) not in sys.argv[4:] and b["key"] not in sys.argv[4:]:
        continue
    if len(sys.argv) <= 4 and b["key"] == "registry":
        continue
    out.append(f"=== {i}. {b['title']}  (row {b['header']}) cols={b['cols']}")
    last = b["items"][-1]["row"] if b["items"] else b["header"]
    for r in range(b["header"] + 1, last + 1):
        vals = [ws.cell(r, c).value for c in range(1, 11)]
        a, label, unit, d, e, f, g, h, i_, j = vals
        if label is None and j is None:
            continue
        nums = " | ".join(f"{v:.2f}" if isinstance(v, (int, float)) else str(v) for v in (d, e, f, g, h, i_) if v is not None)
        out.append(f"r{r} {a if a != '' else ''} {str(label).strip() if label else ''} [{unit or ''}] {nums}")
        if j:
            out.append(f"      > {j}")
Path(sys.argv[3]).write_text("\n".join(out), encoding="utf-8")
print("rows written", len(out))
