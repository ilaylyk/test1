"""Print cached values of a rectangle as a compact grid: grid.py <xlsx> <out.txt> <Sheet!A1:B2> [Sheet!A1:B2 ...]
Errors and formulas are shown as stored in the recalculated file (data_only)."""
import sys
from pathlib import Path

from openpyxl import load_workbook

sys.stdout.reconfigure(encoding="utf-8")
path, out = sys.argv[1], sys.argv[2]
wb = load_workbook(path, data_only=True)
lines = []


def fmt(v):
    if v is None:
        return ""
    if isinstance(v, float):
        return f"{v:.2f}".rstrip("0").rstrip(".") if abs(v) < 1e9 else f"{v:.0f}"
    return str(v)[:28]


for arg in sys.argv[3:]:
    sheet, rng = arg.split("!", 1)
    ws = wb[sheet]
    lines.append(f"=== [{sheet}] {rng}")
    for row in ws[rng]:
        cells = [(c.coordinate, c.value) for c in row if c.value is not None]
        if cells:
            lines.append("  ".join(f"{a}={fmt(v)}" for a, v in cells))
    errs = [(c.coordinate, c.value) for row in ws.iter_rows() for c in row if isinstance(c.value, str) and c.value.startswith("#")]
    lines.append(f"--- errors: {len(errs)} " + " ".join(f"{a}:{v}" for a, v in errs[:40]))
Path(out).write_text("\n".join(lines), encoding="utf-8")
print(len(lines))
