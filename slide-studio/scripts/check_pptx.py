"""Check a native PPTX against its HTML deck, in PowerPoint itself.

PowerPoint wraps the text again, and Thai breaks differ from Chrome's. This opens the .pptx in
PowerPoint (no window), counts the lines in every text frame and table cell, and compares them
with the line counts Chrome produced for the same text:

  more lines    PowerPoint needed more lines than Chrome (the box may still hold them)
  overflow      the text is taller or wider than its box, or a table row has to grow: fix it

    python check_pptx.py "<deck>.html" [--pptx "<deck>.pptx"] [--png DIR]

--png DIR also exports every slide of the PPTX to DIR/slide-NN.png, so the PowerPoint render can
sit beside the HTML render (contact_sheet.py <html-png-dir> --beside DIR).
Exit code 1 = overflow. Without PowerPoint on the machine the check is skipped (exit 0) and says so.
Shapes are matched by slide and name, so shapes renamed in PowerPoint are not compared.
"""
import argparse
import re
import sys
import tempfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("deck", help="the HTML deck the PPTX was built from")
    ap.add_argument("--pptx", help="the PPTX to check (default: next to the deck)")
    ap.add_argument("--png", metavar="DIR", help="export every slide to DIR/slide-NN.png")
    a = ap.parse_args()
    deck = Path(a.deck).resolve()
    pptx = Path(a.pptx).resolve() if a.pptx else deck.with_suffix(".pptx")
    if not pptx.exists():
        raise SystemExit(f"{pptx.name} not found: run build_pptx.py first")
    import ppt_app
    if not ppt_app.available():
        print("check_pptx: skipped, PowerPoint is not installed on this machine.")
        print("  Line counts and the PowerPoint render need PowerPoint (Windows). Open the file on a computer")
        print("  that has it and look at narrow Thai text boxes, or run this script there.")
        return 0
    import build_pptx
    src = deck.read_text(encoding="utf-8")
    sections = re.findall(r'<section class="slide\b.*?</section>', src, re.S)
    opts = argparse.Namespace(template=None, layout=None, no_notes=True, template_art=False)
    with tempfile.TemporaryDirectory() as tmp:
        ctx = build_pptx.build_native(deck, sections, Path(tmp) / "plan.pptx", opts, tmp)
        print(" " * 30, end="\r")
        res = ppt_app.run(pptx, measure=True, png_dir=a.png)
    if not res.get("ok"):
        print(f"check_pptx: PowerPoint could not open {pptx.name}: {res.get('error')}")
        return 2
    if res.get("shapes") is None:
        print("check_pptx: line counts are not available on this system" + (f" ({res['note']})" if res.get("note") else ""))
        if a.png:
            print(f"  PowerPoint render: {res.get('slides')} slides -> {a.png}")
        return 0
    if res.get("slides") != ctx.n_slides:
        print(f"  note: the PPTX has {res.get('slides')} slides, the deck {ctx.n_slides}: rebuild before trusting this check")
    lines, grew, over, matched, moved = ppt_app.compare(ctx.checks, res["shapes"])
    print(f"{pptx.name}: opened in PowerPoint without repair, {res.get('slides')} slides, "
          f"{matched} of {len(ctx.checks)} text frames compared")
    if matched == 0:
        print("  nothing to compare: this looks like a --picture deck or one edited by hand")
    print(f"  {grew} with more lines than in Chrome, {over} overflowing, {moved} breaking at another place")
    for line in lines:
        print(line)
    fonts = res.get("fonts") or []
    if fonts:
        print("  fonts in the file: " + ", ".join(f"{f['name']}{' (embedded)' if f.get('embedded') else ''}" for f in fonts))
    if a.png:
        print(f"  PowerPoint render: {res.get('slides')} slides -> {a.png}")
    return 1 if over else 0


if __name__ == "__main__":
    sys.exit(main())
