"""Print the given rows of a sheet (formula=cached value), writing UTF-8 to the output file."""
import sys
from openpyxl import load_workbook

path, sheet, r1, r2, out = sys.argv[1], sys.argv[2], int(sys.argv[3]), int(sys.argv[4]), sys.argv[5]
wb = load_workbook(path)
ws = wb[sheet]
wsv = load_workbook(path, data_only=True)[sheet]
lines = [f"[{sheet}] state={ws.sheet_state} dim={ws.dimensions} merged={[str(m) for m in ws.merged_cells.ranges]}",
         f"hidden rows={[r for r, d in ws.row_dimensions.items() if d.hidden]}",
         f"hidden cols={[c for c, d in ws.column_dimensions.items() if d.hidden][:60]}"]
for row in ws.iter_rows(min_row=r1, max_row=r2):
    for c in row:
        if c.value is not None:
            v = wsv[c.coordinate].value
            lines.append(f"{c.coordinate}: {c.value!r}" + (f"  => {v!r}" if isinstance(c.value, str) and c.value.startswith('=') else ""))
with open(out, "w", encoding="utf-8") as f:
    f.write("\n".join(lines))
