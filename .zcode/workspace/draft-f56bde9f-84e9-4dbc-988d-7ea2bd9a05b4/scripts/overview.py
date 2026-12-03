"""Per-sheet overview: constants, formulas, external refs, cross-sheet refs, cached errors, year mentions."""
import re
import sys

from openpyxl import load_workbook

sys.stdout.reconfigure(encoding="utf-8")

EXT = re.compile(r"\[\d+\]")
SHEET_REF = re.compile(r"(?:'([^']+)'|([A-Za-zА-Яа-яЁё0-9_. ()\-]+))!")


def main() -> None:
    path = sys.argv[1]
    wb = load_workbook(path, data_only=False)
    wbv = load_workbook(path, data_only=True)
    print(f"== {path}")
    print("idx | sheet | tab | state | consts_num | consts_txt | formulas | ext_ref | cross_sheet | "
          "cached_none | cached_err | years(2016..2030)")
    for i, ws in enumerate(wb.worksheets):
        wsv = wbv[ws.title]
        cn = ct = f = ext = cross = none = err = 0
        years = {}
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if v is None:
                    continue
                if isinstance(v, str) and v.startswith("="):
                    f += 1
                    if EXT.search(v):
                        ext += 1
                    elif SHEET_REF.search(v):
                        cross += 1
                    for y in re.findall(r"(?:20(?:1[6-9]|2[0-9]))", v):
                        years[y] = years.get(y, 0) + 1
                    cv = wsv[c.coordinate].value
                    if cv is None:
                        none += 1
                    elif isinstance(cv, str) and cv.startswith("#"):
                        err += 1
                elif isinstance(v, (int, float)):
                    cn += 1
                else:
                    ct += 1
                    for y in re.findall(r"(?<!\d)(20(?:1[6-9]|2[0-9]))(?!\d)", str(v)):
                        years[y] = years.get(y, 0) + 1
        tab = ws.sheet_properties.tabColor
        tab_s = tab.rgb if tab is not None and tab.type == "rgb" else ("-" if tab is None else f"theme{tab.theme}")
        ys = ",".join(f"{y}:{n}" for y, n in sorted(years.items()))
        print(f"{i:2d} | {ws.title} | {tab_s} | {ws.sheet_state} | {cn} | {ct} | {f} | {ext} | {cross} | {none} | {err} | {ys}")


if __name__ == "__main__":
    main()
