"""Build the 2027 business plan workbook (financial block) from the source BP file.

usage: python -I scripts/bp_build.py inputs/bp2027.xlsx inputs/calc.xlsx work/build.xlsx
"""
import json
import sys
from pathlib import Path

sys.stdout.reconfigure(encoding="utf-8")
sys.path.insert(0, str(Path(__file__).resolve().parent))

from openpyxl import load_workbook

from bp import core, labor, sources, summary


def main() -> None:
    src, calc, out = sys.argv[1:4]
    wb = load_workbook(src)
    sources.build_calculator(wb, calc)
    fx_obj = sources.build_facts(wb)
    a = sources.build_assumptions(wb, fx_obj)
    core.build_75(wb, a, fx_obj)
    core.build_74(wb, a, fx_obj)
    core.build_76(wb, a)
    core.build_77(wb, a, fx_obj)
    labor.build_54(wb, a, fx_obj)
    zp_rows = labor.build_plan_zp(wb, a, fx_obj)
    labor.build_37(wb, a, fx_obj, zp_rows)
    summary.build_vp(wb)
    summary.build_13(wb, a, fx_obj)
    summary.build_68(wb, a, fx_obj)
    wb.calculation.fullCalcOnLoad = True
    wb.save(out)
    registry = {
        "asm": a.row,
        "facts": {"row": fx_obj.row, "qrow": fx_obj.qrow, "by_product": fx_obj.by_product,
                  "bridge": fx_obj.bridge, "month": fx_obj.month},
        "zp": zp_rows,
    }
    Path(out).with_suffix(".registry.json").write_text(json.dumps(registry, ensure_ascii=False, indent=1), encoding="utf-8")
    print(f"saved {out}: {len(wb.sheetnames)} sheets")


if __name__ == "__main__":
    main()
