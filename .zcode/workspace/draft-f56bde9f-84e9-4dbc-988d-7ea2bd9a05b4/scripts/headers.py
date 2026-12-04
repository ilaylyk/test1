"""List the header cells (top rows) of the sheets that mention a growth rate: headers.py <xlsx> <out.txt> <Sheet>[,<Sheet>...]"""
import sys
from pathlib import Path

from openpyxl import load_workbook

sys.stdout.reconfigure(encoding="utf-8")
wb = load_workbook(sys.argv[1], data_only=True)
lines = []
for name in sys.argv[3].split(","):
    ws = wb[name]
    lines.append(f"=== [{name}] state={ws.sheet_state} dim={ws.dimensions}")
    for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 12)):
        for c in row:
            if isinstance(c.value, str) and any(k in c.value.lower() for k in ("темп", "рост", "%", "2026", "2027", "к факт")):
                lines.append(f"{c.coordinate}: {str(c.value)[:90]!r}")
Path(sys.argv[2]).write_text("\n".join(lines), encoding="utf-8")
print(len(lines))
