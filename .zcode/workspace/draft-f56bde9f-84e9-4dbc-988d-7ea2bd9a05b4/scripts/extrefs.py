"""Count cells with external-workbook references per sheet: extrefs.py <xlsx> <out.txt>"""
import re
import sys
from collections import Counter, defaultdict
from pathlib import Path
from openpyxl import load_workbook

sys.stdout.reconfigure(encoding="utf-8")
wb = load_workbook(sys.argv[1])
cnt, sample = Counter(), defaultdict(list)
for ws in wb.worksheets:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("=") and re.search(r"\[\d+\]", c.value):
                cnt[ws.title] += 1
                if len(sample[ws.title]) < 12:
                    sample[ws.title].append(f"{c.coordinate}: {c.value[:110]}")
lines = [f"{n:4d} {t} ({wb[t].sheet_state}, tab {wb[t].sheet_properties.tabColor.rgb if wb[t].sheet_properties.tabColor else '-'})" for t, n in cnt.most_common()]
lines.append("")
for t, _ in cnt.most_common():
    lines.append(f"--- {t}")
    lines.extend("   " + s for s in sample[t])
Path(sys.argv[2]).write_text("\n".join(lines), encoding="utf-8")
print(sum(cnt.values()), "in", len(cnt), "sheets")
