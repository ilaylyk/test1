"""Dump the priced items of the purchases plan (via the builder's reader): zak_items.py <xlsx> <out.txt>"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from openpyxl import load_workbook  # noqa: E402

from bp.cash import ZAK, read_purchases  # noqa: E402

wb = load_workbook(sys.argv[1])
ws = wb[ZAK]
lines = [f"row\tkey\tcategory\tname\tunit\tqty\tyear cost, rub\tcost/1000"]
for src, key, cat, name, unit in read_purchases(wb):
    cost = ws[f"CH{src}"].value
    lines.append(f"{src}\t{key}\t{cat}\t{str(name).strip() if name else name}\t{unit}\t{ws[f'M{src}'].value}\t{cost}\t{round(cost / 1000, 1)}")
Path(sys.argv[2]).write_text("\n".join(lines), encoding="utf-8")
print(len(lines) - 1)
