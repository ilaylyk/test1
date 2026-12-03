"""Build the 2027 business plan workbook (financial block) from the source BP file.

usage: python -I scripts/bp_build.py inputs/bp2027.xlsx inputs/calc.xlsx work/build.xlsx
"""
import json
import sys
from pathlib import Path

sys.stdout.reconfigure(encoding="utf-8")
sys.path.insert(0, str(Path(__file__).resolve().parent))

from openpyxl import load_workbook

from bp import core, crops, labor, livestock, sources, summary


def main() -> None:
    src, calc, out = sys.argv[1:4]
    wb = load_workbook(src)
    external_left = crops.relink(wb)  # references to the workbooks of previous years -> sheets of this workbook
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
    crops.build_11(wb, fx_obj)
    crops.build_23(wb, fx_obj)
    crops.build_13(wb)
    crops.build_vsp(wb)
    crops.build_nzp(wb)
    crops.fix_vp_nzp(wb)
    crops.build_17(wb)
    crops.build_feed(wb)
    crops.build_recipe(wb)
    crops.build_mtz12(wb, a)
    livestock.build_26(wb)
    livestock.build_25(wb, a)
    livestock.build_mtz24(wb)
    wb.calculation.fullCalcOnLoad = True
    wb.save(out)
    registry = {
        "asm": a.row,
        "facts": {"row": fx_obj.row, "qrow": fx_obj.qrow, "by_product": fx_obj.by_product,
                  "bridge": fx_obj.bridge, "month": fx_obj.month},
        "zp": zp_rows,
        "external_left": external_left,
    }
    Path(out).with_suffix(".registry.json").write_text(json.dumps(registry, ensure_ascii=False, indent=1), encoding="utf-8")
    print(f"saved {out}: {len(wb.sheetnames)} sheets")
    print(f"external references left in non-yellow sheets: {len(external_left)}")
    for item in external_left[:60]:
        print("  ", item)


if __name__ == "__main__":
    main()
