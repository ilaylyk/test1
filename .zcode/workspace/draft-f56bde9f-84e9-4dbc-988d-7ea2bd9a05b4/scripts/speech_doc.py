"""The speech for the defence of the business plan as a content JSON for scripts/docx/speech.js.

usage: python -I scripts/speech_doc.py <recalc.xlsx> <content.json>
Then: node scripts/docx/speech.js <content.json> <out.docx>

Every figure of the speech (bp/speech.py) comes from the recalculated model; the script stops when a figure is missing
(a broken template shows as «None», «nan» or an empty number).
"""
import json
import sys
from pathlib import Path

from openpyxl import load_workbook

sys.stdout.reconfigure(encoding="utf-8")
sys.path.insert(0, str(Path(__file__).resolve().parent))  # the isolated mode (-I) does not add the script directory
from bp.speech import CLOSE, OPEN, speech  # noqa: E402

BROKEN = ("{", "}", "None", "nan", "..", "тыс. руб. тыс. руб.", "% %", "  ")


def plain(text):
    """The text as it is read: without the marks of the bold figures and with ordinary spaces."""
    return text.replace(OPEN, "").replace(CLOSE, "").replace("\u00a0", " ")


def main() -> None:
    src, out = sys.argv[1:3]
    doc = speech(load_workbook(src, data_only=True))
    texts = [doc["title"], doc["subtitle"], doc["note"], *(p for block in doc["blocks"] for p in (block["h"], *block["parts"]))]
    bad = [t for t in texts if any(mark in plain(t) for mark in BROKEN) or t.count(OPEN) != t.count(CLOSE)]
    Path(out).write_text(json.dumps(doc, ensure_ascii=False, indent=1), encoding="utf-8")
    print(f"speech: {len(doc['blocks'])} blocks, {doc['words']} words, about {doc['minutes']} minutes; broken texts {len(bad)}")
    sys.exit(1 if bad else 0)


if __name__ == "__main__":
    main()
