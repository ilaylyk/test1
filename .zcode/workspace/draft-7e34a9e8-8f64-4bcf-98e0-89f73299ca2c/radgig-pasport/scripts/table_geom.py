"""Print table geometry of the blank form: column x-boundaries and row y-boundaries.

Usage: python -I table_geom.py <input.pdf> <first_page> <last_page>
Pages are numbered from 1. Coordinates are PDF points with a top-left origin.
"""
import sys
from collections import defaultdict

import pdfplumber


def is_thin_vertical(obj):
    return (obj["x1"] - obj["x0"]) < 1.2 and (obj["bottom"] - obj["top"]) > 3


def is_thin_horizontal(obj):
    return (obj["bottom"] - obj["top"]) < 1.2 and (obj["x1"] - obj["x0"]) > 3


def cluster(values, tol=2.0):
    out = []
    for v in sorted(values):
        if out and v - out[-1][-1] <= tol:
            out[-1].append(v)
        else:
            out.append([v])
    return [sum(g) / len(g) for g in out]


def main(pdf_path, first, last):
    with pdfplumber.open(pdf_path) as pdf:
        for pno in range(first, last + 1):
            page = pdf.pages[pno - 1]
            vlines = [o for o in page.rects if is_thin_vertical(o)]
            hlines = [o for o in page.rects if is_thin_horizontal(o)]
            if not vlines:
                print(f"page {pno}: no tables")
                continue
            # Group vertical lines into tables by contiguous y-ranges.
            vlines.sort(key=lambda o: (round(o["top"], 0), o["x0"]))
            tables = []
            for ln in vlines:
                placed = False
                for t in tables:
                    # same table if y-ranges overlap or touch within 1pt
                    if ln["top"] <= t["y1"] + 1.5 and ln["bottom"] >= t["y0"] - 1.5:
                        t["y0"] = min(t["y0"], ln["top"])
                        t["y1"] = max(t["y1"], ln["bottom"])
                        t["xs"].append(ln["x0"])
                        placed = True
                        break
                if not placed:
                    tables.append({"y0": ln["top"], "y1": ln["bottom"], "xs": [ln["x0"]]})
            print(f"\n===== page {pno}: {len(tables)} table(s) =====")
            for ti, t in enumerate(tables, 1):
                xs = cluster(t["xs"])
                ys = cluster([o["top"] for o in hlines
                              if t["y0"] - 1.5 <= o["top"] <= t["y1"] + 1.5
                              and o["x0"] <= xs[-1] + 1 and o["x1"] >= xs[0] - 1])
                widths = [round(b - a, 1) for a, b in zip(xs, xs[1:])]
                print(f"table {ti}: y {t['y0']:.1f}..{t['y1']:.1f}  x-boundaries={[round(x, 1) for x in xs]}")
                print(f"          col widths={widths} total={sum(widths):.1f}  "
                      f"pct={[round(w / sum(widths) * 100, 1) for w in widths]}")
                print(f"          row boundaries={[round(y, 1) for y in ys]} "
                      f"row heights={[round(b - a, 1) for a, b in zip(ys, ys[1:])]}")
                # partial horizontal lines (merged cells)
                partial = [(round(o["x0"], 1), round(o["x1"], 1), round(o["top"], 1))
                           for o in hlines
                           if t["y0"] - 1.5 <= o["top"] <= t["y1"] + 1.5
                           and not (o["x0"] <= xs[0] + 1 and o["x1"] >= xs[-1] - 1)]
                partial = sorted(set(partial))
                if partial:
                    print(f"          partial h-lines (x0,x1,y)={partial}")
                partial_v = sorted({(round(o["x0"], 1), round(o["top"], 1), round(o["bottom"], 1))
                                    for o in vlines
                                    if o["x0"] in t["xs"] and not (abs(o["top"] - t["y0"]) < 1.5 and abs(o["bottom"] - t["y1"]) < 1.5)})
                if partial_v:
                    print(f"          partial v-lines (x,y0,y1)={partial_v}")


if __name__ == "__main__":
    main(sys.argv[1], int(sys.argv[2]), int(sys.argv[3]))
