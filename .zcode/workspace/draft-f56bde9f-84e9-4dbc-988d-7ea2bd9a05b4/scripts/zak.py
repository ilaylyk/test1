"""Explore the purchases plan: per-block totals of the item rows (numeric index in column B): zak.py <xlsx>"""
import sys

from openpyxl import load_workbook

sys.stdout.reconfigure(encoding="utf-8")
wb = load_workbook(sys.argv[1], data_only=True)
ws = wb["ПЛАН ЗАКУПОК 2027"]
block, total, n = "(head)", 0.0, 0
rows = []
for r in range(15, ws.max_row + 1):
    b = ws[f"B{r}"].value
    if isinstance(b, str) and (b.startswith("Филиал") or "деятельност" in b or b.startswith("Всего")):
        if n:
            print(f"  items {n}: CH sum {total:.1f}")
        total, n = 0.0, 0
        print(f"r{r}: {b[:60]} | F={ws[f'F{r}'].value} | AP={ws[f'AP{r}'].value}")
        continue
    ch = ws[f"CH{r}"].value
    if isinstance(b, (int, float)) and isinstance(ch, (int, float)):
        total += ch
        n += 1
        rows.append(r)
    elif not isinstance(b, (int, float)) and isinstance(ch, (int, float)) and b != "ИТОГИ":
        print(f"   !! r{r}: B={b!r} C={str(ws[f'C{r}'].value)[:30]} CH={ch}")
print(f"  items {n}: CH sum {total:.1f}")
print("item rows", len(rows), rows[:5], rows[-5:])
# formulas in a monthly cost cell
wf = load_workbook(sys.argv[1])["ПЛАН ЗАКУПОК 2027"]
for addr in ("Q18", "V18", "CG18", "CH18", "M18", "O22", "V22", "CH22"):
    print(addr, repr(wf[addr].value))
