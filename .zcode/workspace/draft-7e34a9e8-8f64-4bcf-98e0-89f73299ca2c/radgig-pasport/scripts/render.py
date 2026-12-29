"""Render a .docx through LibreOffice to PDF and then to PNG pages for a visual check.

Usage: python -I render.py <input.docx> <out_dir> [dpi]

LibreOffice is started through the docx skill launcher, which isolates its profile.
"""
import os
import shutil
import subprocess
import sys

DOCX_SKILL_DIR = os.path.join(
    os.path.expanduser("~"), ".zcode", "cli", "plugins", "cache",
    "zcode-plugins-official", "documents", "0.2.10", "skills", "docx",
)
LAUNCHER = os.path.join(DOCX_SKILL_DIR, "..", "..", "scripts", "zcode_libreoffice.py")


def main(docx_path, out_dir, dpi=80):
    docx_path = os.path.abspath(docx_path)
    os.makedirs(out_dir, exist_ok=True)
    for name in os.listdir(out_dir):
        if name.endswith((".png", ".pdf")):
            os.remove(os.path.join(out_dir, name))

    python = sys.executable
    subprocess.run(
        [python, LAUNCHER, "run", "--timeout", "150", "--", "--convert-to", "pdf", "--outdir", out_dir, docx_path],
        check=True, capture_output=True, text=True, timeout=240,
    )
    stem = os.path.splitext(os.path.basename(docx_path))[0]
    pdf_path = os.path.join(out_dir, stem + ".pdf")
    if not os.path.exists(pdf_path):
        raise SystemExit(f"LibreOffice produced no PDF in {out_dir}")

    prefix = os.path.join(out_dir, "page")
    subprocess.run(["pdftoppm", "-r", str(dpi), "-png", pdf_path, prefix], check=True)
    pages = sorted(n for n in os.listdir(out_dir) if n.startswith("page") and n.endswith(".png"))
    print(f"{pdf_path}: {len(pages)} page(s) at {dpi} dpi")

    # A page that carries nothing but its number is a layout bug, not a page.
    import re

    import pdfplumber

    with pdfplumber.open(pdf_path) as pdf:
        blank = [
            number
            for number, page in enumerate(pdf.pages, start=1)
            if not re.sub(r"[\d\s]", "", page.extract_text() or "")
        ]
    if blank:
        print(f"BLANK PAGES: {blank}")
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1], sys.argv[2], int(sys.argv[3]) if len(sys.argv) > 3 else 80))
