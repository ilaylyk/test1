"""Split the built model into the deliverables.

The main workbook keeps exactly the sheets of the source business plan (the same names, order and visibility): the formulas that
referred to the calculation sheets get their recalculated values, the rows the builder added to the forms are hidden (the titles
and the signature lines stay). The calculation workbook keeps the whole model with its calculation sheets visible. The optional
third workbook is the calculation of the material costs by article alone: its references to the model become values.

usage: python -I scripts/split_workbook.py <build.xlsx> <recalc.xlsx> <source.xlsx> <main.xlsx> <calc.xlsx> [<material costs.xlsx>]
"""
import re
import sys
from pathlib import Path

sys.stdout.reconfigure(encoding="utf-8")
sys.path.insert(0, str(Path(__file__).resolve().parent))

from openpyxl import load_workbook

from bp.common import SIGNATORIES, q

SIGN_TITLES = tuple(title for title, _ in SIGNATORIES.values())


def references(names):
    """A formula referring to one of the sheets (quoted or bare)."""
    alt = "|".join(f"{re.escape(q(n))}|{re.escape(n)}" for n in sorted(names, key=len, reverse=True))
    return re.compile(r"(?<![A-Za-zА-Яа-яЁё0-9_])(?:" + alt + r")!")


def freeze(ws, values, pattern, lost):
    """The formulas of the sheet that refer to other sheets get their values; returns their number. A formula without a value in
    the recalculation gets 0, an error of the model (the legacy sheets) — «х»; both are remembered in `lost`."""
    n = 0
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("=") and pattern.search(c.value):
                v = values[ws.title][c.coordinate].value
                if v is None:
                    v = 0
                    lost.append(f"{ws.title}!{c.coordinate}: no value")
                elif isinstance(v, str) and v.startswith("#"):
                    v = "х"
                    lost.append(f"{ws.title}!{c.coordinate}: {values[ws.title][c.coordinate].value}")
                c.value = v
                n += 1
    return n


SIGN_LINE = "_____________________"


def _is_signature(vals):
    texts = [v.strip() for v in vals if isinstance(v, str) and not v.startswith("=")]
    return any(t.startswith(SIGN_LINE[:12]) or t in SIGN_TITLES for t in texts)


def hide_added_rows(ws, src):
    """The rows the builder appended below the table of the source are hidden — the notes, controls, rates and other service
    rows (the titles and the signature lines stay). A row written into a blank row inside the source table stays too: it may be
    an indicator row of the technical spec (the layouts of some forms differ from the draft). Returns (hidden, kept inside)."""
    last = max((c.row for row in src.iter_rows() for c in row if c.value is not None), default=0)
    hidden, kept = [], []
    for r in range(4, ws.max_row + 1):
        vals = [c.value for c in ws[r]]
        if not any(v is not None for v in vals) or _is_signature(vals):
            continue
        if r > last:
            ws.row_dimensions[r].hidden = True
            hidden.append(r)
        elif r > src.max_row or not any(c.value is not None or c.has_style for c in src[r]):
            kept.append(r)
    return hidden, kept


def main() -> None:
    build, recalc, source, out_main, out_calc = sys.argv[1:6]
    out_mz = sys.argv[6] if len(sys.argv) > 6 else None  # the material costs by article as a workbook of their own
    model, values, src = load_workbook(build), load_workbook(recalc, data_only=True), load_workbook(source)
    calc_sheets = [n for n in model.sheetnames if n not in src.sheetnames]
    pattern = references(calc_sheets)
    main = load_workbook(build)
    frozen, lost, hidden, kept = 0, [], {}, {}
    for name in src.sheetnames:
        ws = main[name]
        frozen += freeze(ws, values, pattern, lost)
        hidden[name], kept[name] = hide_added_rows(ws, src[name])
    for name in calc_sheets:
        del main[name]
    main._sheets = [main[name] for name in src.sheetnames]
    states = []
    for name in src.sheetnames:
        if main[name].sheet_state != src[name].sheet_state:
            states.append(f"{name}: {main[name].sheet_state} -> {src[name].sheet_state}")
        main[name].sheet_state = src[name].sheet_state
    main.active = main.sheetnames.index(src.active.title) if src.active.title in main.sheetnames else 0
    main.save(out_main)
    calc = load_workbook(build)
    for name in calc_sheets:
        calc[name].sheet_state = "visible"
    calc.active = calc.sheetnames.index("К_ДОПУЩЕНИЯ 2027") if "К_ДОПУЩЕНИЯ 2027" in calc.sheetnames else 0
    calc.save(out_calc)
    print(f"saved {out_main}: {len(main.sheetnames)} sheets as in the source; formulas replaced by values: {frozen}; "
          f"without a value or with an error in the recalculation: {len(lost)}")
    for item in lost[:10]:
        print("   ", item)
    print("visibility as in the source:", states or "no changes")
    total = sum(len(v) for v in hidden.values())
    print(f"rows appended by the builder and hidden: {total} in {sum(1 for v in hidden.values() if v)} sheets")
    for name, rows in hidden.items():
        if rows:
            print(f"    {name}: {rows}")
    inside = {n: r for n, r in kept.items() if r}
    print(f"rows written into blank rows of the source table (kept visible): {sum(len(r) for r in inside.values())} in {len(inside)} sheets")
    for name, rows in inside.items():
        print(f"    {name}: {rows}")
    print(f"saved {out_calc}: {len(calc.sheetnames)} sheets; the calculation sheets are visible: {calc_sheets}")
    if out_mz:
        mz_sheets = ("МАТЗАТРАТЫ на производство", "ЗАТРАТЫ НА ПРО-ВО и РЕАЛИЗАЦИЮ", "К_МЗ 2027")
        lost_mz = []
        mz = load_workbook(build)
        mz._external_links = []  # the link of the approved sheets is not used here: without it Excel does not ask to update links
        pattern = references([n for n in mz.sheetnames if n not in mz_sheets])  # the references to the model
        for name in mz.sheetnames:
            if name not in mz_sheets:
                del mz[name]
        mz._sheets = [mz[name] for name in mz_sheets]  # the tables first, the calculation behind them
        for name in mz_sheets:
            freeze(mz[name], values, pattern, lost_mz)
        mz.active = 0
        mz.save(out_mz)
        left = sum(1 for name in mz_sheets for row in mz[name].iter_rows() for c in row
                   if isinstance(c.value, str) and c.value.startswith("="))
        print(f"saved {out_mz}: the material costs by article, {len(mz.sheetnames)} sheets; the references to the model are "
              f"replaced by values; formulas inside the file: {left}; without a value: {len(lost_mz)}")


if __name__ == "__main__":
    main()
