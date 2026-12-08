"""Content of the Word document «Обоснование темпов роста показателей бизнес-плана на 2027 год».

The justification sheet of the recalculated workbook in Russian number formatting: section by section, with the registry
of growth rates as an appendix. The wording is the python twin of the live texts of the sheet (justify.render_text).

usage: python -I scripts/doc_content.py <recalc.xlsx> <registry.json> <content.json>
The document is rendered from the JSON by scripts/docx/render.js (docx-js).
"""
import json
import sys
from pathlib import Path

from openpyxl import load_workbook

sys.stdout.reconfigure(encoding="utf-8")
sys.path.insert(0, str(Path(__file__).resolve().parent))  # the isolated mode (-I) does not add the script directory
from bp.common import SIGNATORIES  # noqa: E402
from bp.justify import KNOWN, NUM, Values, _ranges, fmt_ru, render_text  # noqa: E402

TITLE = "Обоснование темпов роста показателей бизнес-плана на 2027 год"
SUBTITLE = "филиал «Бубны» УП «МИНГАЗ»"
INTRO = (
    "Настоящее пояснение подготовлено к бизнес-плану филиала «Бубны» УП «МИНГАЗ» на 2027 год: каждый плановый показатель "
    "2027 года сопровождается обоснованием темпа к оценке 2026 года по схеме «фактор → влияние на показатель».",
    "Графа «2026» — оценка исполнения бизнес-плана 2026 года, графа «2027» — план. Для количественных показателей приведён темп "
    "роста в процентах, для долей, рентабельности и темпов — изменение в пунктах, для цен — индекс к оценке 2026 года; знак «х» — "
    "показатель не применяется. Суммы — в тыс. руб., если единица измерения не указана иначе.",
    "Реестр темпов роста показателей с указанием форм и ячеек бизнес-плана приведён в приложении; расхождения в листах "
    "производственной программы, влияющие на темпы, перечислены в конце документа.",
)
APPENDIX_TITLE = "Приложение. Реестр темпов роста показателей 2027 года к 2026 году"
NOTES_TITLE = "Расхождения в листах производственной программы, влияющие на темпы роста"
NOTES_INTRO = ("Приведённые ниже ячейки листов дают иной темп, чем сводная форма и обоснование. Листы не исправлялись; показатели, "
               "заданные формой сх (надой и удой молока, продажа молока, среднесуточный привес), в сводной форме приведены к форме сх — "
               "расхождения листов производственной программы с ними вынесены на пересогласование.")
CODES = set("#,0.+;-")


def cell_text(value, code):
    """A cell of the sheet as text: a number in the Russian way, «х» and texts as they are."""
    if value is None or isinstance(value, bool):
        return ""
    if isinstance(value, (int, float)):
        return fmt_ru(value, code if code and set(code) <= CODES else NUM)
    return str(value)


def reference(blocks, row):
    """«раздел Г, п. 2»: the section holding the justified row and the number of the nearest numbered row above it."""
    for b in blocks:
        if b["key"] == "registry" or not b["items"] or not b["header"] < row <= b["items"][-1]["row"]:
            continue
        number = next((it["number"] for it in reversed(b["items"]) if it["row"] <= row and it.get("number")), "")
        return f"раздел {b['title'][0]}" + (f", п. {number}" if number != "" else "")
    return ""


def content(wb, reg):
    """The document as a JSON-friendly dict: sections of tables and paragraphs, the appendix, the notes, the signatures."""
    just = reg["just"]
    ws = wb[just["sheet"]]
    values = Values(wb, just["sheet"], just["rows"], just["named"])
    blocks = [dict(b, items=[dict(it) for it in b["items"]]) for b in just["blocks"]]
    for b in blocks:
        for it in b["items"]:
            it["number"] = ws[f"A{it['row']}"].value if it["kind"] == "row" else None

    def cells(cols, row):
        return [cell_text(ws[f"{c}{row}"].value, ws[f"{c}{row}"].number_format) for c in cols]

    sections = []
    for b in blocks[:-1]:
        parts, table = [], None

        def close():  # a table explained by a paragraph after it (no text in the last column): without the text column
            if not any(row["cells"][-1] for row in table["rows"]):
                table["cols"].pop()
                for row in table["rows"]:
                    row["cells"].pop()
            parts.append({"table": table})

        for it in b["items"]:
            if it["kind"] != "row":
                if table:
                    close()
                    table = None
                parts.append({"paragraph": render_text(it["text"], values)})
                continue
            if table is None:
                growth = b["cols"][2].replace("темп, % (доли и рентабельность — п.п.)", "темп, % / п.п.")  # a narrow column
                table = {"cols": ["№", "Показатель", "Ед. изм.", b["cols"][0], b["cols"][1], growth, "Фактор → влияние на показатель"],
                         "rows": []}
            text = render_text(it["text"], values) if it.get("text") else cell_text(ws[f"J{it['row']}"].value, None)
            table["rows"].append({"cells": [str(it["number"] or ""), str(ws[f"B{it['row']}"].value or "").strip(),
                                            str(ws[f"C{it['row']}"].value or ""), *cells("DEF", it["row"]), text],
                                  "sub": not isinstance(it["number"], int), "bold": bool(ws[f"B{it['row']}"].font.bold)})
        if table:
            close()
        sections.append({"title": b["title"], "parts": parts})

    appendix = []
    for entry, it in zip(just["registry"], blocks[-1]["items"]):
        r = it["row"]
        appendix.append({"cells": [str(ws[f"A{r}"].value or ""), str(ws[f"B{r}"].value or "").strip(), str(ws[f"C{r}"].value or ""),
                                   *cells("DEF", r), str(ws[f"G{r}"].value or ""), str(ws[f"H{r}"].value or ""),
                                   reference(blocks, entry["row"])], "sub": False, "bold": False})
    places = {src["form"]: (src["short"], src["col"]) for src in just["sources"]}
    groups: dict = {}  # the cells of one sheet with one reason make a single note: «МОЛОКО 19!M8–26: …»
    for (sheet, row), reason in KNOWN.items():
        groups.setdefault((sheet, reason), []).append(row)
    notes = [f"{places[sheet][0]}!{places[sheet][1]}{_ranges(rows)}: {reason}" for (sheet, reason), rows in groups.items()]
    return {
        "title": TITLE, "subtitle": SUBTITLE, "intro": list(INTRO), "sections": sections,
        "appendix": {"title": APPENDIX_TITLE,
                     "cols": ["№", "Показатель", "Ед. изм.", *blocks[-1]["cols"][:3], "≥ 103 %", "Форма, ячейка темпа",
                              "Обоснование"], "rows": appendix},
        "notes": {"title": NOTES_TITLE, "intro": NOTES_INTRO, "items": notes},
        "signatures": [list(SIGNATORIES[role]) for role in ("director", "zootechnician", "agronomist", "economist")],
    }


def main() -> None:
    src, reg_path, out = sys.argv[1:4]
    doc = content(load_workbook(src, data_only=True), json.loads(Path(reg_path).read_text(encoding="utf-8")))
    Path(out).write_text(json.dumps(doc, ensure_ascii=False, indent=1), encoding="utf-8")
    tables = [p["table"] for s in doc["sections"] for p in s["parts"] if "table" in p]
    texts = [row["cells"][-1] for t in tables if t["cols"][-1].startswith("Фактор") for row in t["rows"]]
    bad = [t for t in texts if not t or "#VALUE" in t or "None" in t or "nan" in t]
    print(f"sections {len(doc['sections'])}, justified rows {len(texts)}, empty or broken texts {len(bad)}, "
          f"registry rows {len(doc['appendix']['rows'])}, notes {len(doc['notes']['items'])}")
    sys.exit(1 if bad else 0)


if __name__ == "__main__":
    main()
