"""Report colour operators found in page content streams and count non-grey pixels.

Usage: python -I color_scan.py <input.pdf> <render_dir>
"""
import os
import re
import subprocess
import sys

from pypdf import PdfReader

COLOR_OP = re.compile(rb"([-+]?[0-9]*\.?[0-9]+(?:[eE][-+]?[0-9]+)?)\s+"
                      rb"([-+]?[0-9]*\.?[0-9]+(?:[eE][-+]?[0-9]+)?)\s+"
                      rb"([-+]?[0-9]*\.?[0-9]+(?:[eE][-+]?[0-9]+)?)\s+(rg|RG)\b")


def main(pdf_path, render_dir):
    reader = PdfReader(pdf_path)
    os.makedirs(render_dir, exist_ok=True)
    for pno, page in enumerate(reader.pages, start=1):
        data = page.get_contents()
        raw = data.get_data() if data is not None else b""
        hits = {}
        for m in COLOR_OP.finditer(raw):
            rgb = tuple(round(float(m.group(i)), 3) for i in (1, 2, 3))
            r, g, b = rgb
            grey = abs(r - g) < 0.02 and abs(g - b) < 0.02
            key = (rgb, m.group(4).decode(), grey)
            hits[key] = hits.get(key, 0) + 1
        coloured = {k: v for k, v in hits.items() if not k[2]}
        print(f"page {pno}: content bytes={len(raw)}, colour ops={len(coloured)}")
        for (rgb, op, _), n in sorted(coloured.items(), key=lambda kv: -kv[1])[:12]:
            print(f"    {op} rgb={rgb} x{n}")
    # Render and count non-grey pixels with a tiny PNG probe via pdftoppm + PIL if present
    try:
        from PIL import Image
    except Exception as exc:
        print(f"PIL not available ({exc}); pixel check skipped")
        return
    prefix = os.path.join(render_dir, "probe")
    subprocess.run(["pdftoppm", "-r", "50", "-png", pdf_path, prefix], check=True)
    for name in sorted(os.listdir(render_dir)):
        if not name.startswith("probe"):
            continue
        img = Image.open(os.path.join(render_dir, name)).convert("RGB")
        img = img.resize((img.width // 2, img.height // 2))
        coloured_px = 0
        sample = {}
        for px in img.getdata():
            r, g, b = px
            if max(r, g, b) - min(r, g, b) > 24:
                coloured_px += 1
                key = (r // 32 * 32, g // 32 * 32, b // 32 * 32)
                sample[key] = sample.get(key, 0) + 1
        top = sorted(sample.items(), key=lambda kv: -kv[1])[:5]
        print(f"{name}: coloured pixels={coloured_px} ({coloured_px / (img.width * img.height):.2%}) top={top}")


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
