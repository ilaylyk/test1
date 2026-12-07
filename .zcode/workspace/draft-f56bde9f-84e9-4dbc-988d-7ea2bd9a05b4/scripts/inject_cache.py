"""Inject the values calculated by LibreOffice into the built workbook as cached values of the formula cells.

Excel recalculates the workbook on open (fullCalcOnLoad), but a viewer that does not calculate — a preview pane, openpyxl with
data_only, LibreOffice with its default for foreign files — shows the cached values; without them the formulas look empty.
The package is copied byte for byte except the worksheet XML: only <v> (and the type) of the cells holding a formula change.

usage: python -I scripts/inject_cache.py <build.xlsx> <recalc.xlsx> <out.xlsx>
"""
import sys
import zipfile
from datetime import date, datetime, time
from pathlib import Path

from lxml import etree
from openpyxl import load_workbook
from openpyxl.utils.datetime import to_excel

sys.stdout.reconfigure(encoding="utf-8")
NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
RNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def sheet_paths(package) -> dict:
    """Sheet title -> the path of its XML inside the package."""
    root = etree.fromstring(package.read("xl/workbook.xml"))
    rels = etree.fromstring(package.read("xl/_rels/workbook.xml.rels"))
    targets = {r.get("Id"): r.get("Target") for r in rels}
    return {s.get("name"): (t.lstrip("/") if (t := targets[s.get(f"{{{RNS}}}id")]).startswith("/xl") else "xl/" + t)
            for s in root.find(f"{{{NS}}}sheets")}


def cached_values(path: Path) -> dict:
    """Sheet title -> {coordinate: value} of the recalculated file."""
    wb = load_workbook(path, data_only=True, read_only=True)
    return {ws.title: {c.coordinate: c.value for row in ws.iter_rows() for c in row if c.value is not None} for ws in wb.worksheets}


def inject(build: Path, recalc: Path, out: Path) -> tuple:
    values, filled, skipped = cached_values(recalc), 0, 0
    with zipfile.ZipFile(build) as zin:
        replaced = {}
        for title, path in sheet_paths(zin).items():
            xml = zin.read(path)
            if b"<f" not in xml:
                continue
            root, sheet, changed = etree.fromstring(xml), values.get(title, {}), False
            for c in root.iter(f"{{{NS}}}c"):
                if c.find(f"{{{NS}}}f") is None:
                    continue
                value = sheet.get(c.get("r"))
                if isinstance(value, (datetime, date, time)):
                    value = to_excel(value)
                if value is None or (isinstance(value, str) and value.startswith("#")):  # no result or an error: left to Excel
                    skipped += 1 if value is not None else 0
                    continue
                v = c.find(f"{{{NS}}}v")
                if v is None:
                    v = etree.SubElement(c, f"{{{NS}}}v")
                if isinstance(value, bool):
                    c.set("t", "b")
                    v.text = "1" if value else "0"
                elif isinstance(value, (int, float)):
                    c.attrib.pop("t", None)
                    v.text = str(int(value)) if float(value).is_integer() else repr(float(value))
                else:
                    c.set("t", "str")
                    v.text = str(value)
                filled, changed = filled + 1, True
            if changed:
                replaced[path] = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
        with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                zout.writestr(item, replaced.get(item.filename, zin.read(item.filename)))
    return filled, skipped


def main() -> None:
    build, recalc, out = (Path(p) for p in sys.argv[1:4])
    filled, skipped = inject(build, recalc, out)
    print(f"cached values written: {filled}; formula cells with an error in the recalculation left without a value: {skipped}; "
          f"saved {out}")
    # the result must open and carry the values
    wb = load_workbook(out, data_only=True)
    control = wb["ВЫРУЧКА ТОВАРН 7.5"]["U29"].value if "ВЫРУЧКА ТОВАРН 7.5" in wb.sheetnames else "—"
    print(f"opened {out.name}: {len(wb.sheetnames)} sheets; 7.5!U29 = {control}")


if __name__ == "__main__":
    main()
