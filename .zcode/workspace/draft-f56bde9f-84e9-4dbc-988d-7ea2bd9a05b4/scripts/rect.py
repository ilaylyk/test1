"""Print a rectangle of a sheet as formula => cached value: rect.py <xlsx> <sheet> <A1:J70> <out.txt> [max_width]"""
import sys
from pathlib import Path
from openpyxl import load_workbook

sys.stdout.reconfigure(encoding="utf-8")
path, sheet, rng, out = sys.argv[1:5]
width = int(sys.argv[5]) if len(sys.argv) > 5 else 110
wb = load_workbook(path)
ws = wb[sheet]
wsv = load_workbook(path, data_only=True)[sheet]
lines = [f"[{sheet}] state={ws.sheet_state} tab={ws.sheet_properties.tabColor.rgb if ws.sheet_properties.tabColor else None} dim={ws.dimensions}",
         f"merged={[str(m) for m in ws.merged_cells.ranges][:80]}",
         f"hidden rows={[r for r, d in ws.row_dimensions.items() if d.hidden][:80]}",
         f"hidden cols={[c for c, d in ws.column_dimensions.items() if d.hidden][:80]}"]
for row in ws[rng]:
    for c in row:
        if c.value is not None:
            v = wsv[c.coordinate].value
            s = f"{c.coordinate}: {str(c.value)[:width]}"
            if isinstance(c.value, str) and c.value.startswith("="):
                s += f" => {str(v)[:24]}"
            lines.append(s)
Path(out).write_text("\n".join(lines), encoding="utf-8")
print(len(lines))
