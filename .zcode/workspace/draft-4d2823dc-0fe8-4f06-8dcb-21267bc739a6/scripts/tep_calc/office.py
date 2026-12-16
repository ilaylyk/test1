"""LibreOffice for the built workbooks: a hard recalculation and the cached values of the formulas.

openpyxl writes formulas without results, so a viewer that does not calculate would show them empty. The built file is
recalculated with LibreOffice through the launcher of the spreadsheet skill (an isolated profile), and the results are
put into the built file as cached values: the package stays exactly as it was built, only <v> of the formula cells changes.
"""
from __future__ import annotations

import shutil
import subprocess
import sys
import zipfile
from datetime import date, datetime, time
from pathlib import Path

from lxml import etree
from openpyxl import load_workbook
from openpyxl.utils.datetime import to_excel

LAUNCHER = Path.home() / ".zcode/cli/plugins/cache/zcode-plugins-official/spreadsheets/0.2.10/scripts/zcode_libreoffice.py"
NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
RNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
ERRORS = ("#DIV/0!", "#N/A", "#NAME?", "#NULL!", "#NUM!", "#REF!", "#VALUE!")


def _launcher(args: list[str], timeout: int) -> subprocess.CompletedProcess:
    return subprocess.run([sys.executable, str(LAUNCHER), *args], capture_output=True, text=True, timeout=timeout + 60)


def recalc(src: Path, dst: Path, timeout: int = 600) -> Path:
    """Copies `src` to `dst` (an ASCII path is safer for LibreOffice) and recalculates the copy in place."""
    dst.parent.mkdir(parents=True, exist_ok=True)
    shutil.copyfile(src, dst)
    res = _launcher(["recalc", "--timeout", str(timeout), str(dst.resolve())], timeout)
    tail = " ".join((res.stdout or "").split()[-12:])
    if res.returncode != 0 or not dst.exists():
        raise RuntimeError(f"LibreOffice could not recalculate {dst}: code {res.returncode}: {tail}")
    return dst


def to_pdf(src: Path, outdir: Path, timeout: int = 300) -> Path:
    """Converts a copy of the workbook to PDF for a visual check."""
    outdir.mkdir(parents=True, exist_ok=True)
    res = _launcher(["run", "--", "--convert-to", "pdf", "--outdir", str(outdir.resolve()), str(src.resolve())], timeout)
    pdf = outdir / (src.stem + ".pdf")
    if res.returncode != 0 or not pdf.exists():
        raise RuntimeError(f"LibreOffice could not convert {src} to PDF: code {res.returncode}: {(res.stdout or '')[-300:]}")
    return pdf


def _sheet_paths(package: zipfile.ZipFile) -> dict[str, str]:
    root = etree.fromstring(package.read("xl/workbook.xml"))
    rels = etree.fromstring(package.read("xl/_rels/workbook.xml.rels"))
    targets = {r.get("Id"): r.get("Target") for r in rels}
    return {s.get("name"): (t.lstrip("/") if (t := targets[s.get(f"{{{RNS}}}id")]).startswith("/xl") else "xl/" + t)
            for s in root.find(f"{{{NS}}}sheets")}


def cached_values(path: Path) -> dict[str, dict[str, object]]:
    """Sheet title -> {coordinate: value} of the calculated file."""
    wb = load_workbook(path, data_only=True, read_only=True)
    return {ws.title: {c.coordinate: c.value for row in ws.iter_rows() for c in row if c.value is not None} for ws in wb.worksheets}


def inject(build: Path, calculated: Path, out: Path) -> tuple[int, int]:
    """Writes the calculated values into `build` as cached values; returns (filled, without a result)."""
    values = cached_values(calculated)
    filled, missing = 0, 0
    with zipfile.ZipFile(build) as zin:
        replaced = {}
        for title, path in _sheet_paths(zin).items():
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
                if value is None:  # LibreOffice gave no result: Excel calculates the file when it opens it
                    missing += 1
                    continue
                v = c.find(f"{{{NS}}}v")
                if v is None:
                    v = etree.SubElement(c, f"{{{NS}}}v")
                if isinstance(value, str) and value in ERRORS:
                    c.set("t", "e")
                    v.text = value
                elif isinstance(value, bool):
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
        out.parent.mkdir(parents=True, exist_ok=True)
        with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                zout.writestr(item, replaced.get(item.filename, zin.read(item.filename)))
    return filled, missing
