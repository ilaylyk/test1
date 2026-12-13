"""The branch form «ТЭП (2)» 2026–2030 with the revised headcount of 2027.

One input cell of the filled form of 08.12.2026 changes — F54, the average headcount of 2027; the revenue and the value
added per a worker (F56 = F45 / F54, F58 = F57 / F54) and their rates to 2026 follow by the formulas of the form, so the
form and the business plan show the same figures. The copy is recalculated with LibreOffice and gets the cached values
like the other files of the package; the filled form itself is not touched.

usage: python -I scripts/revise_form.py <filled form.xlsx> <out.xlsx>
"""
import sys
from pathlib import Path

from openpyxl import load_workbook

sys.stdout.reconfigure(encoding="utf-8")
sys.path.insert(0, str(Path(__file__).resolve().parent))
from bp.sources import HC_FORM_2027, HC_TOTAL_2027  # noqa: E402
import inject_cache  # noqa: E402
import recalc  # noqa: E402

SHEET, HC_CELL = "ТЭП (2)", "F54"
ROWS = {"hc": 54, "rev_emp": 56, "va": 57, "va_emp": 58}  # the rows of the sheet of the form: the plan of 2027 is column F
LABELS = {"hc": "Среднесписочная численность работающих", "rev_emp": "Выручка  в расчете на 1 среднесписочного работника"}


def revise(wb) -> dict:
    """Sets the headcount of 2027 in the form; returns the figures the form will show (the formulas of the form in Python)."""
    ws = wb[SHEET]
    for key, label in LABELS.items():  # the layout of the form of the branch: the rows are found by their names
        if str(ws[f"A{ROWS[key]}"].value or "").strip() != label.strip():
            raise SystemExit(f"the form has no «{label}» in A{ROWS[key]}: {ws[f'A{ROWS[key]}'].value!r}")
    if ws[HC_CELL].value != HC_FORM_2027:
        raise SystemExit(f"{SHEET}!{HC_CELL} holds {ws[HC_CELL].value!r}, the form of 08.12.2026 held {HC_FORM_2027}: the form is not the one of the revision")
    ws[HC_CELL] = HC_TOTAL_2027
    revenue, va, base = ws["F45"].value, ws[f"F{ROWS['va']}"].value, ws[f"D{ROWS['rev_emp']}"].value
    return {"hc": HC_TOTAL_2027, "rev_emp": revenue / HC_TOTAL_2027, "rev_emp_rate": revenue / HC_TOTAL_2027 / base * 100,
            "va_emp": va / HC_TOTAL_2027, "va_emp_rate": va / HC_TOTAL_2027 / ws[f"D{ROWS['va_emp']}"].value * 100}


def main() -> None:
    src, out = Path(sys.argv[1]), Path(sys.argv[2])
    expected = revise(load_workbook(src))
    raw, calculated = out.with_name(out.stem + "_raw.xlsx"), out.with_name(out.stem + "_recalc.xlsx")
    wb = load_workbook(src)
    revise(wb)
    wb.calculation.fullCalcOnLoad = True
    wb.save(raw)
    recalc.recalc(raw, calculated)  # the two files stay next to the result as in the other steps of the pipeline
    filled, _ = inject_cache.inject(raw, calculated, out)
    ws = load_workbook(out, data_only=True)[SHEET]
    print(f"{SHEET}!{HC_CELL} = {ws[HC_CELL].value}; the revenue per a worker {ws[f'F{ROWS['rev_emp']}'].value:.2f} "
          f"({ws[f'H{ROWS['rev_emp']}'].value:.1f} % to 2026), the value added per a worker {ws[f'F{ROWS['va_emp']}'].value:.2f} "
          f"({ws[f'H{ROWS['va_emp']}'].value:.1f} %); expected {expected['rev_emp_rate']:.1f} / {expected['va_emp_rate']:.1f} %; "
          f"cached values {filled}; saved {out.name}")


if __name__ == "__main__":
    main()
