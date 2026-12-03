"""Print cell styles for a range: number format, font (name, size, bold), fill, borders, alignment."""
import sys

from openpyxl import load_workbook

sys.stdout.reconfigure(encoding="utf-8")


def main() -> None:
    path, sheet = sys.argv[1], sys.argv[2]
    ranges = sys.argv[3:]
    wb = load_workbook(path)
    ws = wb[sheet]
    print(f"[{sheet}] freeze={ws.freeze_panes} print_area={ws.print_area} landscape={ws.page_setup.orientation}")
    widths = {k: round(v.width, 1) for k, v in ws.column_dimensions.items() if v.width}
    print("col widths:", widths)
    print("merged:", [str(r) for r in ws.merged_cells.ranges][:80])
    for rng in ranges:
        for row in ws[rng]:
            for c in row:
                f = c.font
                b = c.border
                sides = "".join(s[0] for s, v in (("L", b.left), ("R", b.right), ("T", b.top), ("B", b.bottom)) if v and v.style)
                fill = c.fill.fgColor.rgb if c.fill and c.fill.fill_type else None
                print(f"  {c.coordinate}: nf='{c.number_format}' font={f.name}/{f.sz}{'/b' if f.b else ''} fill={fill} "
                      f"border={sides} h={c.alignment.horizontal} wrap={c.alignment.wrap_text}")


if __name__ == "__main__":
    main()
