"""Build the 2027 business plan workbook (financial block) from the source BP file.

usage: python -I scripts/bp_build.py inputs/bp2027.xlsx inputs/calc4/calc_v2.xlsx work/build.xlsx [inputs/dop/mz_analiz.xlsx] [inputs/dop/vp2026.xlsx]
The optional fourth file is the example of the branch «Анализ материальных затрат …» — the material costs by article in the
context of months are built on it. The optional fifth file is the expected gross output of the branch (the estimate of 2026 by
product); without it the default path of sources.SRC_VP is used.
"""
import json
import sys
from pathlib import Path

sys.stdout.reconfigure(encoding="utf-8")
sys.path.insert(0, str(Path(__file__).resolve().parent))

from openpyxl import load_workbook

from bp import cash, core, crops, justify, labor, livestock, misc, mz, programme, sources, summary
from bp.common import drop_unused_links, external_cells, freeze_external, freeze_refs

# sheets built by this script (their layout and meaning are those of the plan of 2027)
REBUILT = (core.REV75, core.COST74, core.FIN76, core.PLAN77, labor.P54, labor.T37, labor.PZP, summary.S68, summary.T13, summary.VP,
           crops.T11, crops.T23, crops.T13C, crops.NZP, crops.VSP, crops.BAL, crops.FEED, crops.RECIPE, crops.MTZ12, crops.MTZ24,
           livestock.C25, livestock.W26, livestock.T28, livestock.T29, cash.CASH_M, cash.CASH_Y, cash.PURCH,
           misc.F51, misc.F52, misc.F53, misc.F55, misc.F47, misc.F48, misc.F49, misc.ZP, misc.DBST, justify.JUST, mz.MZ, mz.ZATR)
# sheets kept from the source that referred to the sheets rebuilt here: their references are frozen at the values of the source
FREEZE = (cash.CASH_26, "121", "Лист4", "ВП", "Лист9")


def main() -> None:
    src, calc, out = sys.argv[1:4]
    example = sys.argv[4] if len(sys.argv) > 4 else None  # the example of the material costs by article (optional)
    vp_file = Path(sys.argv[5]) if len(sys.argv) > 5 else Path(sources.SRC_VP)  # the expected gross output of 2026 (optional)
    if not vp_file.exists():
        sys.exit(f"the expected gross output of 2026 is not found: {vp_file}")
    wb = load_workbook(src)
    external_left = crops.relink(wb)  # references to the workbooks of previous years -> sheets of this workbook
    programme_edits = programme.recalc(wb)  # the yellow sheets follow the form: the plan of 2027 and the estimate of 2026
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
    summary.build_vp(wb, a, fx_obj, vp_file)
    summary.build_13(wb, a, fx_obj)
    summary.build_68(wb, a, fx_obj)
    crops.build_11(wb, fx_obj)
    crops.build_23(wb, fx_obj)
    crops.build_13(wb, a)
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
    livestock.build_feed_rate(wb, fx_obj)
    livestock.build_feed_security(wb)
    purch = cash.build_purchases(wb)
    cash_rows = cash.build_cash_monthly(wb, a, purch)
    cash.fix_cash_2026(wb)
    balance = cash.build_balance(wb, cash_rows, purch)  # «Баланс» in the layout of the source file
    rows = {
        "51": misc.build_51(wb),
        "52": misc.build_52(wb, fx_obj),
        "53": misc.build_53(wb, a, cash_rows),
        "55": misc.build_55(wb, a, purch),
        "47": misc.build_47(wb, purch),
        "48": misc.build_48(wb, purch),
        "49": misc.build_49(wb, purch),
        "zp": misc.build_zp(wb, a),
        "dbst": misc.build_dbst(wb, a, cash_rows),
    }
    mz_info = mz.build(wb, a, cash_rows, mz.read_example(example)) if example else None  # the material costs by article
    just = justify.build(wb, a, cash_rows, rows, mz_info)  # the justification sheet and its registry
    wb["ТРУД 37"].sheet_state = "visible"
    cached = load_workbook(src, data_only=True)
    frozen, no_value = freeze_refs(wb, cached, FREEZE, REBUILT)
    ext_frozen = freeze_external(wb, cached, ("ВП 2025 -",))  # a hidden legacy sheet: its links to the file of 2025 are not needed
    links_dropped = drop_unused_links(wb)
    external_left = external_cells(wb)  # what is left after the whole build
    wb.calculation.fullCalcOnLoad = True
    wb.save(out)
    registry = {
        "asm": a.row,
        "programme": programme_edits,
        "facts": {"row": fx_obj.row, "qrow": fx_obj.qrow, "by_product": fx_obj.by_product,
                  "bridge": fx_obj.bridge, "month": fx_obj.month},
        "zp": zp_rows,
        "external_left": external_left,
        "purch": purch,
        "cash_rows": cash_rows,
        "balance": balance,
        "forms": rows,
        "just": just,
        "frozen": frozen,
        "frozen_no_value": no_value,
        "ext_frozen": ext_frozen,
        "links_dropped": links_dropped,
        "links_left": [link.file_link.Target for link in wb._external_links],
        "mz": mz_info,
    }
    Path(out).with_suffix(".registry.json").write_text(json.dumps(registry, ensure_ascii=False, indent=1), encoding="utf-8")
    print(f"saved {out}: {len(wb.sheetnames)} sheets")
    print(f"references to the rebuilt sheets frozen in the kept sheets: {len(frozen)} cells; without a cached value: {len(no_value)}")
    for item in no_value[:20]:
        print("  ", item)
    print(f"links to other workbooks frozen in the hidden legacy sheet: {len(ext_frozen)} cells; the links forgotten: {links_dropped}")
    print(f"external references left (all of them in the approved yellow sheets): {len(external_left)}")
    for item in external_left[:6]:
        print("  ", item)


if __name__ == "__main__":
    main()
