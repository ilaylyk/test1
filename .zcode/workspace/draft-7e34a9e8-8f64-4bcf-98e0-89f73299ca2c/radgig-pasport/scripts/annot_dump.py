"""Dump PDF annotations (highlights and friends) together with the text they cover.

Usage: python -I annot_dump.py <input.pdf> [words.json]
The optional second argument writes a JSON list of covered words per annotation.
"""
import json
import sys

import pdfplumber
from pypdf import PdfReader


def color_of(obj):
    if obj is None:
        return None
    try:
        vals = [float(v) for v in obj]
    except Exception:
        return str(obj)
    return "#%02X%02X%02X" % tuple(int(round(v * 255)) for v in vals[:3])


def main(pdf_path, out_json=None):
    reader = PdfReader(pdf_path)
    result = []
    with pdfplumber.open(pdf_path) as plumber:
        for pno, page in enumerate(reader.pages, start=1):
            annots = page.get("/Annots")
            if not annots:
                print(f"page {pno}: no annotations")
                continue
            plumber_page = plumber.pages[pno - 1]
            words = plumber_page.extract_words(
                keep_blank_chars=False, use_text_flow=False, extra_attrs=["size"]
            )
            # pdfplumber origin is top-left, PDF annots are bottom-left based
            page_height = float(plumber_page.height)
            for idx, ref in enumerate(annots, start=1):
                annot = ref.get_object()
                subtype = annot.get("/Subtype")
                rect = [float(v) for v in annot.get("/Rect", [0, 0, 0, 0])]
                title = annot.get("/T")
                contents = annot.get("/Contents")
                quads = annot.get("/QuadPoints")
                boxes = []
                if quads:
                    q = [float(v) for v in quads]
                    for i in range(0, len(q), 8):
                        xs = q[i:i + 8:2]
                        ys = q[i + 1:i + 8:2]
                        boxes.append((min(xs), min(ys), max(xs), max(ys)))
                else:
                    boxes.append(tuple(rect))
                covered = []
                for (x0, y0, x1, y1) in boxes:
                    top0 = page_height - y1
                    top1 = page_height - y0
                    for w in words:
                        cx = (w["x0"] + w["x1"]) / 2
                        cy = (w["top"] + w["bottom"]) / 2
                        if x0 - 1 <= cx <= x1 + 1 and top0 - 1 <= cy <= top1 + 1:
                            if w["text"] not in covered:
                                covered.append(w["text"])
                info = {
                    "page": pno,
                    "index": idx,
                    "subtype": str(subtype),
                    "rect": [round(v, 1) for v in rect],
                    "color": color_of(annot.get("/C")),
                    "interior": color_of(annot.get("/IC")),
                    "opacity": annot.get("/CA"),
                    "title": str(title) if title else None,
                    "contents": str(contents) if contents else None,
                    "boxes": [[round(v, 1) for v in b] for b in boxes],
                    "text": " ".join(covered),
                }
                result.append(info)
                print(
                    f"p{pno} #{idx} {info['subtype']} color={info['color']} "
                    f"interior={info['interior']} rect={info['rect']}\n"
                    f"    text: {info['text']}"
                    + (f"\n    note: {info['contents']}" if info["contents"] else "")
                )
    if out_json:
        with open(out_json, "w", encoding="utf-8") as fh:
            json.dump(result, fh, ensure_ascii=False, indent=1)
    print(f"\nTOTAL annotations: {len(result)}")


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2] if len(sys.argv) > 2 else None)
