"""Put every rendered slide on one image so you can look at the whole deck at once.

    python contact_sheet.py <dir-with-slide-NN.png> [out.png] [--cols 3]
    python contact_sheet.py <html-png-dir> [out.png] --beside <pptx-png-dir> [--per 6]

Writes <dir>/sheet.png by default (640x360 thumbnails). Read the sheet, then open single
slides at full size for anything doubtful.

--beside DIR lays each slide next to the same slide from DIR: the HTML render (left) and the
PowerPoint render of the native PPTX (right, from build_pptx.py --png or check_pptx.py --png),
one pair per row at 960x540. --per N starts a new sheet every N slides (sheet-1.png, sheet-2.png, ...),
so the pairs stay large enough to compare.
"""
import argparse
from pathlib import Path

from PIL import Image, ImageDraw


def tag(draw, x, y, text):
    draw.rectangle([x, y, x + 12 + 7 * len(text), y + 22], fill="#000000")
    draw.text((x + 6, y + 5), text, fill="#FFFFFF")


def beside(d, other, out, per):
    fs = sorted(d.glob("slide-*.png"))
    w, h, pad = 960, 540, 10
    chunks = [fs[i:i + per] for i in range(0, len(fs), per)] if per else [fs]
    made = []
    for k, chunk in enumerate(chunks, 1):
        sheet = Image.new("RGB", (2 * w + 3 * pad, len(chunk) * (h + pad) + pad), "#8A8F96")
        draw = ImageDraw.Draw(sheet)
        for i, f in enumerate(chunk):
            y = pad + i * (h + pad)
            for j, src in enumerate((f, other / f.name)):
                x = pad + j * (w + pad)
                if src.exists():
                    sheet.paste(Image.open(src).convert("RGB").resize((w, h), Image.LANCZOS), (x, y))
                else:
                    draw.text((x + 20, y + 20), f"missing: {src.name}", fill="#FFFFFF")
                tag(draw, x, y, f"{int(f.stem.split('-')[-1])} {'HTML' if j == 0 else 'PPTX'}")
        path = out if len(chunks) == 1 else out.with_name(f"{out.stem}-{k}{out.suffix}")
        sheet.save(path)
        made.append(path)
    print(f"{len(fs)} slides, HTML beside PPTX -> " + ", ".join(str(p) for p in made))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("dir")
    ap.add_argument("out", nargs="?")
    ap.add_argument("--cols", type=int, default=3)
    ap.add_argument("--beside", metavar="DIR", help="second render of the same slides (the PPTX), shown to the right")
    ap.add_argument("--per", type=int, default=6, help="with --beside: slides per sheet (0 = all on one)")
    a = ap.parse_args()
    d = Path(a.dir)
    fs = sorted(d.glob("slide-*.png"))
    if not fs:
        raise SystemExit(f"no slide-*.png in {d}")
    if a.beside:
        beside(d, Path(a.beside), Path(a.out) if a.out else d / "sheet-beside.png", a.per)
        return
    w, h, pad, cols = 640, 360, 10, a.cols
    rows = (len(fs) + cols - 1) // cols
    sheet = Image.new("RGB", (cols * w + (cols + 1) * pad, rows * h + (rows + 1) * pad), "#8A8F96")
    draw = ImageDraw.Draw(sheet)
    for i, f in enumerate(fs):
        x, y = pad + (i % cols) * (w + pad), pad + (i // cols) * (h + pad)
        sheet.paste(Image.open(f).convert("RGB").resize((w, h)), (x, y))
        tag(draw, x, y, str(i + 1))
    out = Path(a.out) if a.out else d / "sheet.png"
    sheet.save(out)
    print(f"{len(fs)} slides -> {out}")


if __name__ == "__main__":
    main()
