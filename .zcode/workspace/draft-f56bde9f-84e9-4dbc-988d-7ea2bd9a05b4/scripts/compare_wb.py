"""Compare cached values of two workbooks sheet by sheet and print a summary of differences.

Usage: compare_wb.py <orig.xlsx> <recalc.xlsx> <out_txt> [--show N]
"""
import argparse
import math
import sys

from openpyxl import load_workbook


def same(a, b) -> bool:
    if isinstance(a, (int, float)) and isinstance(b, (int, float)) and not isinstance(a, bool) and not isinstance(b, bool):
        if math.isnan(a) or math.isnan(b):
            return math.isnan(a) and math.isnan(b)
        return math.isclose(a, b, rel_tol=1e-6, abs_tol=1e-6)
    return a == b


def main() -> None:
    sys.stdout.reconfigure(encoding="utf-8")
    ap = argparse.ArgumentParser()
    ap.add_argument("orig")
    ap.add_argument("recalc")
    ap.add_argument("out")
    ap.add_argument("--show", type=int, default=25)
    a = ap.parse_args()
    wa = load_workbook(a.orig, data_only=True)
    wb = load_workbook(a.recalc, data_only=True)
    with open(a.out, "w", encoding="utf-8") as out:
        for ws in wa.worksheets:
            if ws.title not in wb.sheetnames:
                out.write(f"## {ws.title}: MISSING in recalc\n")
                continue
            w2 = wb[ws.title]
            diffs, errs_o, errs_r, none_r = [], 0, 0, 0
            max_r = max(ws.max_row, w2.max_row)
            max_c = max(ws.max_column, w2.max_column)
            for row in ws.iter_rows(min_row=1, max_row=max_r, max_col=max_c):
                for c in row:
                    v1 = c.value
                    v2 = w2[c.coordinate].value
                    if isinstance(v1, str) and v1.startswith("#"):
                        errs_o += 1
                    if isinstance(v2, str) and v2.startswith("#"):
                        errs_r += 1
                    if v2 is None and v1 is not None:
                        none_r += 1
                    if not same(v1, v2):
                        diffs.append((c.coordinate, v1, v2))
            out.write(f"## [{ws.title}] dims orig={ws.dimensions} recalc={w2.dimensions} diffs={len(diffs)} "
                      f"errs_orig={errs_o} errs_recalc={errs_r} none_recalc={none_r}\n")
            for coord, v1, v2 in diffs[: a.show]:
                out.write(f"    {coord}: {v1!r} -> {v2!r}\n")
            if len(diffs) > a.show:
                out.write(f"    ... +{len(diffs) - a.show} more\n")


if __name__ == "__main__":
    main()
