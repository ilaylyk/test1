"""Print workbook structure: sheets, tab colors, visibility, dimensions, merged counts."""
import sys

from openpyxl import load_workbook


def main(path: str) -> None:
    sys.stdout.reconfigure(encoding="utf-8")
    wb = load_workbook(path, data_only=False)
    print(f"== {path}")
    print(f"sheets={len(wb.sheetnames)} sheetnames={wb.sheetnames}")
    for ws in wb.worksheets:
        color = ws.sheet_properties.tabColor
        color_s = color.rgb if color is not None and color.type == "rgb" else (
            f"theme{color.theme}" if color is not None else None)
        state = ws.sheet_state
        hidden_rows = sum(1 for d in ws.row_dimensions.values() if d.hidden)
        hidden_cols = sum(1 for d in ws.column_dimensions.values() if d.hidden)
        print(f"  [{ws.title}] state={state} tab={color_s} dim={ws.dimensions} "
              f"max_row={ws.max_row} max_col={ws.max_column} merged={len(ws.merged_cells.ranges)} "
              f"hidden_rows={hidden_rows} hidden_cols={hidden_cols}")


if __name__ == "__main__":
    for p in sys.argv[1:]:
        main(p)
