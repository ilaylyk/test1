"""Independent check of a packed passport .docx with python-docx.

Usage: python -I verify_docx.py <passport.docx> [--final]

The generator has its own JS tests; this one re-reads the real file the way Word
would and reports what a reader sees: pages setup, tables, fonts, marks.
Exit code 1 when a check fails.
"""
import re
import sys
import zipfile

from docx import Document
from docx.shared import Twips

A4 = (11906, 16838)
MARGINS = {"top": 1134, "bottom": 1134, "left": 1417, "right": 1134}
TEXT_WIDTH = A4[0] - MARGINS["left"] - MARGINS["right"]
# Items of the form in the order a reader meets them; checked as prefixes of paragraphs.
ITEMS = [
    "1. Полное и сокращенное наименование", "2. Должность, фамилия", "2.1. руководителя",
    "2.2. руководителя структурного", "3. Перечень документов", "4. Перечень работ с ИИИ",
    "5. Сведения об использовании", "6. Сведения о персонале:", "7. Вероятность радиационных",
    "8. Сведения об ИИИ:", "8.1. устройства, генерирующие", "8.2. открытые ИИИ:", "8.3. закрытые ИИИ:",
    "8.4. сведения о радиоактивных отходах:", "8.4.1. хранящихся у пользователя ИИИ:",
    "8.4.2. переданных пользователем ИИИ", "9. Количество превышений:", "9.1. основных пределов",
    "9.2. доз облучения", "9.3. доз при планируемом", "9.4. доз облучения населения",
    "9.5. граничных доз облучения", "10. Информация о радиационной обстановке:",
    "10.1. результаты радиационного контроля:", "10.2. результаты индивидуального",
    "11. Выбросы, сбросы", "12. Характеристика радиоактивного", "13. Количество персонала",
    "14. Принятые меры", "15. Степень готовности", "16. Анализ нарушений",
    "17. Анализ эффективности", "18. Сведения о проведенных", "19. Основные запланированные",
    "20. Приложения к настоящему",
]
# Number of grid columns of every form table, in document order.
TABLE_GRID = [4, 3, 3, 6, 4, 4, 4, 5, 5, 3, 5, 5, 6, 6, 4]


def check(condition, ok, message, failures):
    status = "ok  " if ok else "FAIL"
    print(f"  [{status}] {message}")
    if not ok:
        failures.append(message)


def grid_widths(table):
    grid = table._tbl.tblGrid
    return [int(col.get("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}w")) for col in grid]


def main(path, final=False):
    failures = []
    document = Document(path)
    section = document.sections[0]
    page = (int(section.page_width / Twips(1)), int(section.page_height / Twips(1)))
    margins = {
        side: int(getattr(section, f"{side}_margin") / Twips(1))
        for side in ("top", "bottom", "left", "right")
    }
    print(path)
    print("Page setup")
    check(page == A4, page == A4, f"page is A4 {page}", failures)
    check(margins == MARGINS, margins == MARGINS, f"margins are 20/20/25/20 mm {margins}", failures)

    paragraphs = document.paragraphs
    print("Text")
    starts = [p.text for p in paragraphs]
    cursor = 0
    ordered = True
    for item in ITEMS:
        index = next((i for i in range(cursor, len(starts)) if starts[i].startswith(item)), None)
        if index is None:
            ordered = False
            print(f"  [FAIL] item not found in order: {item}")
            failures.append(f"item not found in order: {item}")
            continue
        cursor = index + 1
    check(ordered, ordered, f"all {len(ITEMS)} item labels are present verbatim and in order", failures)

    body_text = "\n".join(p.text for p in paragraphs)
    for table in document.tables:
        for row in table.rows:
            for cell in row.cells:
                body_text += "\n" + cell.text
    check("{{" not in body_text, "{{" not in body_text, "no raw token leaked", failures)
    if final:
        marks = re.findall(r"\[\d+\]", body_text)
        check(not marks, not marks, f"no [n] marks left (found {len(marks)})", failures)
        highlights = count_highlights(path)
        check(highlights == 0, highlights == 0, f"no highlighting left (found {highlights} runs)", failures)
    else:
        numbers = sorted({int(n) for n in re.findall(r"\[(\d+)\]", body_text)})
        check(numbers == list(range(1, len(numbers) + 1)), bool(numbers), f"open questions are numbered 1..{len(numbers)}", failures)

    print("Tables")
    form_tables = document.tables[1:-1]
    check(len(document.tables) == 17, len(document.tables) == 17,
          f"17 tables: 15 form tables + approval stamp + signature block (found {len(document.tables)})", failures)
    grids_ok = len(form_tables) == len(TABLE_GRID) and all(
        len(grid_widths(t)) == n for t, n in zip(form_tables, TABLE_GRID)
    )
    check(grids_ok, grids_ok, "column counts of the form tables match the form", failures)
    widths = [sum(grid_widths(t)) for t in form_tables]
    check(all(w == TEXT_WIDTH for w in widths), all(w == TEXT_WIDTH for w in widths),
          f"every form table is {TEXT_WIDTH} twips wide (got {sorted(set(widths))})", failures)
    header_cells = sum(1 for t in form_tables for row in t.rows for cell in row.cells if "Полное наименование документа" in cell.text)
    check(header_cells == 1, header_cells == 1, "header text is not duplicated by merged cells", failures)

    print("Fonts")
    fonts = {run.font.name for p in paragraphs for run in p.runs}
    for table in document.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    fonts.update(run.font.name for run in p.runs)
    check(fonts <= {"Times New Roman", None}, fonts <= {"Times New Roman", None}, f"only Times New Roman is used {sorted(map(str, fonts))}", failures)

    print("RESULT:", "PASS" if not failures else f"FAIL ({len(failures)})")
    return 1 if failures else 0


def count_highlights(path):
    with zipfile.ZipFile(path) as archive:
        xml = archive.read("word/document.xml").decode("utf-8")
    return len(re.findall(r"<w:highlight w:val=\"(?!none)[a-zA-Z]+\"", xml))


if __name__ == "__main__":
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    sys.exit(main(args[0], "--final" in sys.argv[1:]))
