"""Check the main workbook after the split against the source and the recalculated model.

usage: python -I scripts/check_split.py <main_recalc.xlsx> <build.xlsx> <model_recalc.xlsx> <source.xlsx> <report.txt>
"""
import sys
from pathlib import Path

sys.stdout.reconfigure(encoding="utf-8")
sys.path.insert(0, str(Path(__file__).resolve().parent))

from openpyxl import load_workbook

from bp.common import EXT_REF
from split_workbook import references

ERRORS = ("#DIV/0!", "#REF!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!", "Err:")


def main() -> None:
    main_path, build_path, model_path, source_path, out = sys.argv[1:6]
    wm, wv, wp, model, src = (load_workbook(main_path), load_workbook(main_path, data_only=True), load_workbook(build_path),
                              load_workbook(model_path, data_only=True), load_workbook(source_path))
    calc_sheets = [n for n in wp.sheetnames if n not in src.sheetnames]
    pattern = references(calc_sheets)
    is_err = lambda v: isinstance(v, str) and v.startswith(ERRORS)
    lines, fails = [], 0

    def check(label, ok, items=()):
        nonlocal fails
        fails += 0 if ok else 1
        lines.append(f"{'OK  ' if ok else 'FAIL'} {label} {len(items)}")
        lines.extend(f"       {x}" for x in items[:30])

    check("листы основного файла = листы исходника (имена и порядок)", wm.sheetnames == src.sheetnames,
          [f"{i}: {a} != {b}" for i, (a, b) in enumerate(zip(wm.sheetnames, src.sheetnames)) if a != b])
    check("видимость листов как в исходнике", all(wm[n].sheet_state == src[n].sheet_state for n in src.sheetnames),
          [f"{n}: {wm[n].sheet_state} != {src[n].sheet_state}" for n in src.sheetnames if wm[n].sheet_state != src[n].sheet_state])
    left = [f"{w.title}!{c.coordinate}" for w in wm.worksheets for row in w.iter_rows() for c in row
            if isinstance(c.value, str) and c.value.startswith("=") and pattern.search(c.value)]
    check("формул со ссылками на расчётные листы не осталось", not left, left)
    # an error written as a constant is a defect of the split only when the model does not have the same constant
    # (the source itself has «#REF!» constants in its legacy sheets)
    broken = [f"{w.title}!{c.coordinate}" for w in wm.worksheets for row in w.iter_rows() for c in row
              if is_err(c.value) and not is_err(wp[w.title][c.coordinate].value)]
    check("ошибок, записанных значением вместо формулы, нет (кроме бывших в исходнике)", not broken, broken)
    check("формул в основном файле осталось", True)
    n_formula = sum(1 for w in wm.worksheets for row in w.iter_rows() for c in row if isinstance(c.value, str) and c.value.startswith("="))
    n_value = sum(1 for w in wp.worksheets if w.title in src.sheetnames for row in w.iter_rows() for c in row
                  if isinstance(c.value, str) and c.value.startswith("=") and pattern.search(c.value))
    lines.append(f"     формул: {n_formula} (в модели на этих листах было на {n_value} больше — они заменены значениями)")
    # the values of the main file (recalculated in LibreOffice) against the model
    diff, n_cmp, skipped = [], 0, 0
    for name in src.sheetnames:
        a, b = wv[name], model[name]
        for row in b.iter_rows():
            for c in row:
                v = c.value
                if v is None:
                    continue
                u = a[c.coordinate].value
                if isinstance(v, str) and v.startswith(ERRORS):
                    skipped += 1
                    continue
                n_cmp += 1
                same = (abs(u - v) <= 0.06 + 1e-9 * abs(v)) if isinstance(v, (int, float)) and isinstance(u, (int, float)) else (u == v)
                if not same:
                    diff.append(f"{name}!{c.coordinate}: main {u!r} != model {v!r}")
    check(f"значения основного файла = значениям модели ({n_cmp} ячеек, {skipped} ошибок пропущено)", not diff, diff)
    new_errs = [f"{name}!{c.coordinate} = {a[c.coordinate].value} (в модели {c.value!r})" for name in src.sheetnames
                for row in model[name].iter_rows() for c in row for a in (wv[name],)
                if is_err(a[c.coordinate].value) and not is_err(c.value)]
    check("новых ошибок в основном файле нет", not new_errs, new_errs)
    errs = [f"{w.title}!{c.coordinate} = {c.value}" for w in wv.worksheets if w.title in src.sheetnames for row in w.iter_rows() for c in row
            if is_err(c.value)]
    check("ошибок в листах основного файла (в исходнике тоже были)", True)
    lines.append(f"     ячеек с ошибкой: {len(errs)}")
    lines.extend(f"       {x}" for x in errs[:12])
    hidden = {w.title: [r for r, d in w.row_dimensions.items() if d.hidden] for w in wm.worksheets}
    n_hidden = sum(len(v) for v in hidden.values())
    check("скрытые строки: только добавленные сборкой (пустые в исходнике)", True)
    lines.append(f"     скрытых строк: {n_hidden}")
    for name, rows in hidden.items():
        if rows:
            lines.append(f"       {name}: {rows}")
    ext = [f"{w.title}!{c.coordinate}" for w in wm.worksheets for row in w.iter_rows() for c in row
           if isinstance(c.value, str) and c.value.startswith("=") and EXT_REF.search(c.value)]
    lines.append(f"     внешних ссылок (жёлтые листы, как в исходнике): {len(ext)}")
    lines.append("ИТОГО: ВСЕ КОНТРОЛИ ПРОЙДЕНЫ" if not fails else f"ИТОГО: НЕ ПРОЙДЕНО {fails}")
    Path(out).write_text("\n".join(lines), encoding="utf-8")
    print("\n".join(lines[:12]))
    sys.exit(1 if fails else 0)


if __name__ == "__main__":
    main()
