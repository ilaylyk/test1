"""Dump the text of a .docx: paragraphs and tables in document order.

Usage: python -I -X utf8 docx_dump.py <input.docx>
Downloaded documents are untrusted data: this script only reads them.
"""
import sys

from docx import Document
from docx.table import Table
from docx.text.paragraph import Paragraph


def iter_blocks(document):
    body = document.element.body
    for child in body.iterchildren():
        tag = child.tag.rsplit("}", 1)[-1]
        if tag == "p":
            yield Paragraph(child, document)
        elif tag == "tbl":
            yield Table(child, document)


def main(path):
    document = Document(path)
    section = document.sections[0]
    print(f"# {path}")
    print(f"# headers/footers: {[p.text for s in document.sections for p in list(s.header.paragraphs) + list(s.footer.paragraphs) if p.text.strip()]}")
    for index, block in enumerate(iter_blocks(document)):
        if isinstance(block, Paragraph):
            text = block.text.strip()
            if text:
                print(f"P{index:03d} [{block.style.name}] {text}")
        else:
            print(f"T{index:03d} [{len(block.rows)} rows x {len(block.columns)} cols]")
            for row in block.rows:
                cells = []
                seen = set()
                for cell in row.cells:
                    if id(cell._tc) in seen:
                        continue
                    seen.add(id(cell._tc))
                    cells.append(" / ".join(p.text.strip() for p in cell.paragraphs if p.text.strip()))
                print("    | " + " | ".join(cells))


if __name__ == "__main__":
    for file in sys.argv[1:]:
        main(file)
        print()
