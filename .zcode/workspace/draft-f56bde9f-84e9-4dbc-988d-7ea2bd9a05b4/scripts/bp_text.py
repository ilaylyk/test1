"""The Word document of the business plan 2027 with its sections 2–6 written in.

The document of the customer is read-only; the result is a new file. Its section 1 (the production part) stays as it is.
The headings of the other sections are kept, their numbering is aligned with the table of contents (section 4 «Прочие
виды деятельности» is added, the finances become section 5, the balance — 6), and the blank paragraphs that held their
place give way to the text and the tables built from the recalculated model by bp.plan_text. The formatting follows
the document: Times New Roman 14, a first-line indent of 1.25 cm, single spacing. The tables take the width of the
text: a number never wraps (the font goes down to 8 pt in the widest table), a label wraps; the header row repeats on
the next page and a row does not split across pages.

usage: python -I scripts/bp_text.py <text_v3.docx> <recalc.xlsx> <out.docx>
"""
import copy
import re
import sys
from pathlib import Path

from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, Twips
from docx.text.paragraph import Paragraph
from openpyxl import load_workbook

sys.stdout.reconfigure(encoding="utf-8")
sys.path.insert(0, str(Path(__file__).resolve().parent))  # the isolated mode (-I) does not add the script directory
from bp import plan_text as T  # noqa: E402

FONT, BODY, INDENT, TEXT_WIDTH = "Times New Roman", 14, 709, 9355  # the font, the size and the indent of the template; its text width in twips
HEAD_FILL, CELL_MARGINS, HALF_EM, BOLD_EM = "E7E6E6", 2 * 85 + 15, 0.5, 0.6  # a character of Times is about half an em wide, more when bold
JUSTIFY, LEFT, CENTER, RIGHT = (getattr(WD_ALIGN_PARAGRAPH, name) for name in ("JUSTIFY", "LEFT", "CENTER", "RIGHT"))
ALIGN = {"l": LEFT, "r": RIGHT}
OLD_CH5, OLD_CH6 = "4. ФИНАНСОВЫЕ ПОКАЗАТЕЛИ", "5. БАЛАНС РАСХОДОВ И ДОХОДОВ НА 2027 ГОД,"
CH1 = "1. Итоги работы за 2026 год и план на 2027 год"  # the production part of the customer
RENUMBER = tuple((f"4.{k} ", f"5.{k} ") for k in range(1, 9))
CHAPTERS = (T.CH2, T.CH3, T.CH4, T.CH5, T.CH6A)


def set_text(par, text):
    """The text of a paragraph in its first run; the other runs go (the formatting of the first run stays)."""
    for run in par.runs[1:]:
        run._r.getparent().remove(run._r)
    if par.runs:
        par.runs[0].text = text
    else:
        par.add_run(text)


def font(run, size, bold=False):
    run.font.name, run.font.size, run.bold = FONT, Pt(size), bold
    fonts = run._r.get_or_add_rPr().find(qn("w:rFonts"))
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        fonts.set(qn(attr), FONT)


def format_par(par, align=JUSTIFY, indent=INDENT, before=0.0, keep=False):
    pf = par.paragraph_format
    par.alignment = align
    pf.first_line_indent, pf.left_indent = Twips(indent), Twips(0)
    pf.space_before, pf.space_after, pf.line_spacing = Pt(before), Pt(0), 1.0
    pf.keep_with_next = keep


def is_blank(par):
    """An empty paragraph of the template; a page break inside it does not save it — the chapters get their own breaks."""
    return not par.text.strip() and not par._p.findall(".//" + qn("w:drawing"))


def wrap(text, limit):
    """The words of a header, line by line, so that a line needs at most `limit` characters of the bold font."""
    lines = []
    for part in text.split("\n"):
        line = ""
        for word in part.split():
            if line and len(line) + 1 + len(word) > limit:
                lines.append(line)
                line = word
            else:
                line = f"{line} {word}".strip()
        lines.append(line)
    return "\n".join(lines)


def column_widths(header, rows, align, size):
    """The widths of the columns in twips for the font of `size`, or None when the table does not fit: a numeric column
    takes its longest figure (and the longest word of its bold header), the text column takes what is left — as long as
    its longest word fits in it."""
    em = lambda units: int(units * size * 20) + CELL_MARGINS
    column = lambda i: (header[i], *(row[i] for row in rows))
    word = lambda i: max(len(w) for cell in column(i) for w in re.split(r"[\s\n]+", cell) if w)
    figure = lambda i: max((len(row[i]) for row in rows), default=0)  # a figure of the column: it does not wrap
    fixed = [em(max(3 * HALF_EM, figure(i) * HALF_EM, word(i) * BOLD_EM)) if a == "r" else 0 for i, a in enumerate(align)]
    rest = TEXT_WIDTH - sum(fixed)
    return None if rest < em(word(0) * HALF_EM) else [f or rest for f in fixed]


class Writer:
    """Inserts the blocks of a heading after it, moving a cursor along the body of the document."""

    def __init__(self, doc):
        self.doc = doc

    def paragraph(self, after, text, before=0.0):
        par = self.doc.add_paragraph()
        format_par(par, before=before)
        font(par.add_run(text), BODY)
        after.addnext(par._p)
        return par._p

    def caption(self, after, text, before=6.0):
        par = self.doc.add_paragraph()
        format_par(par, LEFT, indent=0, before=before, keep=True)
        font(par.add_run(text), BODY)
        after.addnext(par._p)
        return par._p

    def table(self, after, spec):
        header, rows, align = spec["header"], spec["rows"], spec["align"]
        for size in (11, 10, 9, 8):  # as large as the text width allows
            widths = column_widths(header, rows, align, size)
            if widths:
                break
        else:
            raise ValueError(f"the table does not fit the text width: {spec['caption']}")
        table = self.doc.add_table(rows=1 + len(rows), cols=len(header))
        table.style, table.alignment, table.autofit = self.doc.styles["Table Grid"], WD_TABLE_ALIGNMENT.CENTER, False
        tblPr = table._tbl.tblPr
        tblW = tblPr.find(qn("w:tblW"))
        tblW.set(qn("w:w"), str(sum(widths)))
        tblW.set(qn("w:type"), "dxa")
        layout = OxmlElement("w:tblLayout")
        layout.set(qn("w:type"), "fixed")
        mar = OxmlElement("w:tblCellMar")
        for side, value in (("top", 50), ("left", 85), ("bottom", 50), ("right", 85)):
            el = OxmlElement(f"w:{side}")
            el.set(qn("w:w"), str(value))
            el.set(qn("w:type"), "dxa")
            mar.append(el)
        look = tblPr.find(qn("w:tblLook"))
        look.addprevious(layout)
        look.addprevious(mar)

        def fill(cell, text, alignment, bold=False, head=False):
            par = cell.paragraphs[0]
            format_par(par, alignment, indent=0)
            font(par.add_run(text), size, bold)  # a line break of the header becomes <w:br/>
            if head:
                shd = OxmlElement("w:shd")
                for attr, value in (("w:val", "clear"), ("w:color", "auto"), ("w:fill", HEAD_FILL)):
                    shd.set(qn(attr), value)
                cell._tc.get_or_add_tcPr().insert_element_before(shd, "w:noWrap", "w:tcMar", "w:textDirection", "w:tcFitText", "w:vAlign", "w:hideMark")
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

        for i, text in enumerate(header):  # the header is broken into lines here, not by the word processor inside a word
            limit = max(1, int((widths[i] - CELL_MARGINS) / (BOLD_EM * size * 20)))
            fill(table.rows[0].cells[i], wrap(text, limit), CENTER, bold=True, head=True)
        for r, row in enumerate(rows):
            for i, text in enumerate(row):
                fill(table.rows[r + 1].cells[i], text, ALIGN[align[i]], bold=r in spec["bold"])
        for k, row in enumerate(table.rows):
            trPr = row._tr.get_or_add_trPr()
            trPr.append(OxmlElement("w:cantSplit"))
            if k == 0:
                trPr.append(OxmlElement("w:tblHeader"))
            for i, cell in enumerate(row.cells):
                cell.width = Twips(widths[i])
        for i, column in enumerate(table.columns):
            column.width = Twips(widths[i])
        after.addnext(table._tbl)
        return table._tbl

    def blocks(self, heading, blocks):
        """The blocks of one heading, in order, right after it; the heading stays with what follows it."""
        heading.paragraph_format.keep_with_next = True
        cursor, after_table = heading._p, False
        for block in blocks:
            if "text" in block:
                cursor = self.paragraph(cursor, block["text"], before=6.0 if after_table else 0.0)
                after_table = False
            else:
                cursor = self.caption(cursor, block["caption"], before=8.0 if after_table else 6.0)
                cursor = self.table(cursor, block)
                after_table = True


def headings(doc):
    """The paragraphs of the body by their text: the last occurrence — the body follows the table of contents."""
    return {par.text.strip(): par for par in doc.paragraphs}


def build(src: Path, recalc: Path, out: Path) -> dict:
    doc = Document(src)
    blank_before = len([p for p in doc.paragraphs if is_blank(p)])
    for old, new in RENUMBER:  # the numbering of the body follows the table of contents
        par = next(p for p in doc.paragraphs if p.text.strip().startswith(old))
        set_text(par, new + par.text.strip()[len(old):])
    set_text(headings(doc)[OLD_CH5], T.CH5)
    set_text(headings(doc)[OLD_CH6], T.CH6A)
    chapter3 = headings(doc)[T.CH3]  # the model of the new chapter heading
    chapter4 = copy.deepcopy(chapter3._p)
    headings(doc)[T.CH5]._p.addprevious(chapter4)
    set_text(Paragraph(chapter4, chapter3._parent), T.CH4)
    found = headings(doc)
    content = T.content(load_workbook(recalc, data_only=True))
    unknown = [key for key in content if key not in found]
    if unknown:
        raise KeyError(f"the document has no heading for: {unknown}")
    # the blank paragraphs that held the place of sections 2–6: after the chapter 2 of the body, and before it up to section 1
    paragraphs = doc.paragraphs
    first = next(i for i, p in enumerate(paragraphs) if p._p is found[T.CH2]._p)
    removed = 0
    for par in paragraphs[first:]:
        if is_blank(par):
            par._p.getparent().remove(par._p)
            removed += 1
    for par in reversed(paragraphs[:first]):
        if not is_blank(par):
            break
        par._p.getparent().remove(par._p)
        removed += 1
    for key in CHAPTERS:  # every chapter starts on a new page
        found[key].paragraph_format.page_break_before = True
    # section 1 of the customer was pushed to a new page by a run of empty paragraphs: a page break before it does the same
    chapter1 = next(p for p in reversed(paragraphs) if p.text.strip().startswith(CH1))
    chapter1.paragraph_format.page_break_before = True
    for par in reversed(paragraphs[:paragraphs.index(chapter1)]):
        if not is_blank(par):
            break
        par._p.getparent().remove(par._p)
        removed += 1
    writer = Writer(doc)
    for key, blocks in content.items():
        writer.blocks(found[key], blocks)
    tables = len(doc.tables)
    doc.save(out)
    return {"headings": len(content), "blocks": sum(len(b) for b in content.values()), "tables_added": tables - 5,
            "blank_removed": removed, "blank_before": blank_before, "blank_after": len([p for p in doc.paragraphs if is_blank(p)])}


def main() -> None:
    src, recalc, out = (Path(p) for p in sys.argv[1:4])
    if out.resolve() == src.resolve():
        sys.exit("the input document is read-only: name another file for the result")
    info = build(src, recalc, out)
    print(f"saved {out}: {info}")


if __name__ == "__main__":
    main()
