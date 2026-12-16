"""Render a workbook to PDF (LibreOffice through the launcher) and its pages to PNG, to look at them.

usage: python -I render.py <file.xlsx> <work dir> <ascii stem> <first page> <last page> [dpi]
The copy for LibreOffice has an ASCII name; the pages come out as <work dir>/<stem>-<page>.png.
"""
import shutil
import subprocess
import sys
from pathlib import Path

sys.stdout.reconfigure(encoding="utf-8")
sys.path.insert(0, str(Path(__file__).resolve().parent))
from tep_calc import office  # noqa: E402

BIN = Path.home() / ".zcode/preinstalled-tools/production/bin"


def main():
    src, work, stem, first, last = Path(sys.argv[1]), Path(sys.argv[2]), sys.argv[3], int(sys.argv[4]), int(sys.argv[5])
    dpi = sys.argv[6] if len(sys.argv) > 6 else "80"
    work.mkdir(parents=True, exist_ok=True)
    copy = work / f"{stem}.xlsx"
    shutil.copyfile(src, copy)
    pdf = office.to_pdf(copy, work)
    info = subprocess.run([str(BIN / "pdfinfo.exe"), str(pdf)], capture_output=True, text=True, encoding="utf-8", errors="replace")
    pages = [line for line in (info.stdout or "").splitlines() if line.startswith("Pages")]
    subprocess.run([str(BIN / "pdftoppm.exe"), "-r", dpi, "-png", "-f", str(first), "-l", str(last), str(pdf), str(work / stem)],
                   check=True)
    print(f"{pdf.name}: {pages}; pages {first}-{last} -> {work / (stem + '-<page>.png')}")
    for png in sorted(work.glob(f"{stem}-*.png")):
        print("  ", png.name, png.stat().st_size)


if __name__ == "__main__":
    main()
