"""Report external links, defined names and data validations of a workbook: links.py <xlsx>"""
import sys
from openpyxl import load_workbook

sys.stdout.reconfigure(encoding="utf-8")
wb = load_workbook(sys.argv[1])
print("external links:", len(wb._external_links))
for el in wb._external_links:
    try:
        print("  ", el.file_link.Target)
    except Exception as exc:  # noqa: BLE001
        print("  ?", exc)
print("defined names:", list(wb.defined_names.keys())[:40] if hasattr(wb.defined_names, "keys") else wb.defined_names)
cnt = 0
for ws in wb.worksheets:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("=") and "[" in c.value and "]" in c.value:
                cnt += 1
                if cnt <= 40:
                    print("  ext ref:", ws.title, c.coordinate, c.value[:80])
print("cells with external refs:", cnt)
