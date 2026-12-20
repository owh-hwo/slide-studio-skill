"""Convert an HTML slide deck to an editable PPTX: native text, shapes, tables, charts and diagrams.

The HTML deck stays the source; the PPTX is a one-way export that people can edit in PowerPoint
(a rebuild overwrites those edits). Headless Chrome lays every slide out, a script measures each
box and its text, and this script writes them as PowerPoint objects on a 20 x 11.25 in slide
(1 CSS px = 1 pt). Diagrams drawn with dg.py become shapes joined by glued connectors, dg charts
become real charts (Edit Data works); a diagram that cannot be drawn as shapes becomes a picture
in its own box, never the whole slide. Speaker notes go into the notes pane (bold kept).

    python build_pptx.py "<deck>.html"                    # native objects, next to the deck
        [--verify] [--png DIR]      count lines in PowerPoint against Chrome, export slide PNGs
        [--template client.pptx] [--layout "Name"]        use a client's master, theme and title layout
        [--template-art]            with --template: also show the master's own art on the slides
        [--no-embed]                do not re-save with embedded fonts
        [--no-notes]                leave the speaker notes out (client decks)
        [--picture]                 old behaviour: one 3840x2160 picture per slide
        [-o out.pptx]

Needs python-pptx and Pillow. With PowerPoint on the machine the fonts are installed for the user
when missing and embedded in the file; without it the file is written un-embedded.
PermissionError = the .pptx is open in PowerPoint (a ~$ lock file shows it); close it and re-run.
"""
import argparse
import html
import json
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

from PIL import Image, ImageStat
from pptx import Presentation
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml import parse_xml
from pptx.util import Emu

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
from chrome import HEADLESS  # noqa: E402

PW, PH = 12192000, 6858000        # --picture: 13.333 x 7.5 in
NW, NH = 24384000, 13716000       # native: 20 x 11.25 in, 1 px = 1 pt
# theme.json colour -> PowerPoint theme slot (and the name shapes use for it)
SLOTS = [("ink", "dk1", "tx1"), ("surface", "lt1", "bg1"), ("brand", "dk2", "tx2"), ("grey", "lt2", "bg2"),
         ("accent", "accent1", "accent1"), ("hl", "accent2", "accent2"), ("brand2", "accent3", "accent3"),
         ("good", "accent4", "accent4"), ("warn", "accent5", "accent5"), ("bad", "accent6", "accent6"),
         ("accent", "hlink", None), ("muted", "folHlink", None)]


def render(deck, i, png):
    # a near-uniform image is a slide caught before it painted: retry, then fail loudly
    for _ in range(3):
        subprocess.run([*HEADLESS, "--hide-scrollbars", "--force-device-scale-factor=2",
                        "--window-size=1920,1080", "--virtual-time-budget=4000",
                        f"--screenshot={png}", deck.as_uri() + f"?preview={i}"],
                       capture_output=True, timeout=120)
        if png.exists() and ImageStat.Stat(Image.open(png).convert("L")).stddev[0] > 2:
            return
    raise SystemExit(f"render failed for slide {i} (missing or blank)")


def note_paragraphs(section):
    """<aside class="notes"> -> list of paragraphs, each a list of (text, bold) runs."""
    m = re.search(r'<aside class="notes">(.*?)</aside>', section, re.S)
    if not m:
        return []
    body = m.group(1)
    blocks = re.findall(r"<(?:p|li)\b[^>]*>(.*?)</(?:p|li)>", body, re.S) or [body]
    paras = []
    for b in blocks:
        runs = []
        for part in re.split(r"(<(?:strong|b)\b[^>]*>.*?</(?:strong|b)>)", b, flags=re.S):
            bold = bool(re.match(r"<(?:strong|b)\b", part))
            text = html.unescape(re.sub(r"<[^>]+>", "", part))
            text = re.sub(r"\s+", " ", text)
            if text.strip():
                runs.append((text, bold))
        if runs:
            runs[0] = (runs[0][0].lstrip(), runs[0][1])
            runs[-1] = (runs[-1][0].rstrip(), runs[-1][1])
            paras.append(runs)
    return paras


def add_notes(slide, section):
    paras = note_paragraphs(section)
    if not paras:
        return False
    tf = slide.notes_slide.notes_text_frame
    for k, runs in enumerate(paras):
        p = tf.paragraphs[0] if k == 0 else tf.add_paragraph()
        for text, bold in runs:
            r = p.add_run()
            r.text = text
            r.font.bold = bold
    return True


def finish(prs):
    """Open in the normal view, and refuse to write a file that PowerPoint would want to repair."""
    broken = []
    for part in prs.part.package.iter_parts():
        name = str(part.partname)
        if name == "/ppt/viewProps.xml":
            part._blob = re.sub(rb'lastView="\w+"', b'lastView="sldView"', part.blob, count=1)
        root = getattr(part, "_element", None)
        if root is None:
            continue
        for body in root.iter("{*}txBody"):
            if body.find("{*}p") is None:
                who = body.getparent().find(".//{*}cNvPr")
                broken.append(f"{name}: {who.get('name') if who is not None else 'table cell'}")
    if broken:
        raise SystemExit("not written: text body without a paragraph, PowerPoint would ask to repair the file:\n  "
                         + "\n  ".join(broken))


def save(prs, out):
    finish(prs)
    try:
        prs.save(out)
    except PermissionError:
        raise SystemExit(f"cannot write {out.name}: it is open in PowerPoint. Close it and run again.")


def build_picture(deck, sections, out, notes=True):
    prs = Presentation()
    prs.slide_width, prs.slide_height = Emu(PW), Emu(PH)
    blank = prs.slide_layouts[6]
    with tempfile.TemporaryDirectory() as tmp:
        for i, sec in enumerate(sections, 1):
            png = Path(tmp) / f"s{i:02d}.png"
            render(deck, i, png)
            slide = prs.slides.add_slide(blank)
            slide.shapes.add_picture(str(png), 0, 0, Emu(PW), Emu(PH))
            if notes:
                add_notes(slide, sec)
            print(f"  slide {i}/{len(sections)}", end="\r")
    save(prs, out)
    n_notes = sum(1 for s in sections if 'class="notes"' in s)
    print(f"{out.name}: {len(sections)} slides as pictures" + (f", {n_notes} with notes" if notes else ", no notes"))


# ---------------------------------------------------------------- master, layouts, theme
def _bg_xml(hex_):
    return parse_xml('<p:bg xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
                     'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:bgPr><a:solidFill>'
                     f'<a:srgbClr val="{hex_.lstrip("#").upper()}"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>')


def set_bg(part_el, hex_):
    """Solid background on a slide / layout / master element."""
    csld = part_el.find("{http://schemas.openxmlformats.org/presentationml/2006/main}cSld")
    for old in csld.findall("{http://schemas.openxmlformats.org/presentationml/2006/main}bg"):
        csld.remove(old)
    csld.insert(0, _bg_xml(hex_))


def _theme_fonts(x, sans):
    """Major and minor theme fonts (latin, ea, cs, Thai) -> the deck font."""
    def fonts(m):
        body = re.sub(r'<a:latin typeface="[^"]*"', f'<a:latin typeface="{sans}"', m.group(2), count=1)
        body = re.sub(r'<a:ea typeface="[^"]*"', f'<a:ea typeface="{sans}"', body, count=1)
        body = re.sub(r'<a:cs typeface="[^"]*"', f'<a:cs typeface="{sans}"', body, count=1)
        body = re.sub(r'<a:font script="Thai" typeface="[^"]*"/>', f'<a:font script="Thai" typeface="{sans}"/>', body)
        if 'script="Thai"' not in body:
            body += f'<a:font script="Thai" typeface="{sans}"/>'
        return m.group(1) + body + m.group(3)

    x = re.sub(r"(<a:majorFont>)(.*?)(</a:majorFont>)", fonts, x, flags=re.S)
    return re.sub(r"(<a:minorFont>)(.*?)(</a:minorFont>)", fonts, x, flags=re.S)


def _theme_xml(blob, theme, sans, mono):
    x = blob.decode("utf-8")
    c = theme["colors"]
    for key, slot, _ in SLOTS:
        x = re.sub(rf"<a:{slot}>.*?</a:{slot}>", f'<a:{slot}><a:srgbClr val="{c[key].lstrip("#").upper()}"/></a:{slot}>', x, flags=re.S)
    x = _theme_fonts(x, sans)
    label = html.escape(theme.get("label") or theme.get("name") or "deck", quote=True)
    x = re.sub(r'(<a:theme [^>]*name=")[^"]*"', rf'\g<1>Slide Studio {label}"', x, count=1)
    x = re.sub(r'(<a:clrScheme name=")[^"]*"', rf'\g<1>{label}"', x, count=1)
    x = re.sub(r'(<a:fontScheme name=")[^"]*"', rf'\g<1>{sans}"', x, count=1)
    return x.encode("utf-8")


def new_presentation(theme, sans, mono, cover_bg, section_bg):
    """Master, three title layouts (Cover, Section, Content) and a PowerPoint theme from the deck's theme.json."""
    prs = Presentation()
    old_w, old_h = prs.slide_width, prs.slide_height
    prs.slide_width, prs.slide_height = Emu(NW), Emu(NH)
    master = prs.slide_master
    layouts = list(prs.slide_layouts)
    cover, section, content = layouts[0], layouts[2], layouts[5]
    for lay in layouts:
        if lay not in (cover, section, content):
            prs.slide_layouts.remove(lay)
    sx, sy = NW / old_w, NH / old_h
    for part in (master, cover, section, content):
        for xf in part._element.xpath(".//a:xfrm"):
            off, ext = xf.find("{*}off"), xf.find("{*}ext")
            if off is not None and ext is not None:
                off.set("x", str(int(int(off.get("x")) * sx))); off.set("y", str(int(int(off.get("y")) * sy)))
                ext.set("cx", str(int(int(ext.get("cx")) * sx))); ext.set("cy", str(int(int(ext.get("cy")) * sy)))
    for lay in (cover, section, content):
        for sh in list(lay.placeholders):
            kind = str(sh.placeholder_format.type)
            if "TITLE" not in kind or "SUBTITLE" in kind:
                sh._element.getparent().remove(sh._element)
    for lay, name in ((cover, "Cover"), (section, "Section"), (content, "Content")):
        lay._element.find("{*}cSld").set("name", name)
    c = theme["colors"] if theme else {}
    paper = c.get("paper", "#FFFFFF")
    set_bg(master._element, paper)
    set_bg(content._element, paper)
    set_bg(cover._element, cover_bg or c.get("brand", "#1F2937"))
    set_bg(section._element, section_bg or c.get("brand2", c.get("brand", "#1F2937")))
    if theme:
        tp = master.part.part_related_by(RT.THEME)
        tp._blob = _theme_xml(tp.blob, theme, sans, mono)
        # title style: left, bold, brand colour, no shrinking
        A = "http://schemas.openxmlformats.org/drawingml/2006/main"
        for lvl in master._element.xpath("./p:txStyles/p:titleStyle/a:lvl1pPr"):
            lvl.set("algn", "l")
            for d in lvl.findall(f"{{{A}}}defRPr"):
                d.set("sz", "5000"); d.set("b", "1")
                for ch in list(d):
                    if ch.tag in (f"{{{A}}}solidFill",):
                        d.remove(ch)
                d.insert(0, parse_xml(f'<a:solidFill xmlns:a="{A}"><a:schemeClr val="tx2"/></a:solidFill>'))
        for bp in master._element.xpath("./p:cSld/p:spTree/p:sp[p:nvSpPr/p:nvPr/p:ph[@type='title']]/p:txBody/a:bodyPr"):
            for ch in list(bp):
                bp.remove(ch)
            bp.append(parse_xml(f'<a:noAutofit xmlns:a="{A}"/>'))
            bp.set("anchor", "t")
    scheme = {c[key]: name for key, _, name in SLOTS if name and key in c} if theme else {}
    return prs, {"cover": cover, "section": section, "content": content}, scheme


def open_template(path, layout_name, art=False):
    """A client's .pptx: keep its master, drop its slides, pick (or complete) a layout with a title."""
    prs = Presentation(str(path))
    ids = prs.slides._sldIdLst
    for sld in list(ids):
        prs.part.drop_rel(sld.rId)
        ids.remove(sld)
    layouts = list(prs.slide_layouts)
    lay = None
    if layout_name:
        lay = next((x for x in layouts if x.name.strip().lower() == layout_name.strip().lower()), None)
        if lay is None:
            raise SystemExit(f'layout "{layout_name}" not found in {Path(path).name}. It has: ' + ", ".join(f'"{x.name}"' for x in layouts))
    if lay is None:
        def has_title(x):
            return any("TITLE" in str(p.placeholder_format.type) and "SUB" not in str(p.placeholder_format.type) for p in x.placeholders)
        lay = (next((x for x in layouts if has_title(x) and "only" in x.name.lower()), None)
               or next((x for x in layouts if has_title(x)), None) or layouts[0])
    if not any("TITLE" in str(p.placeholder_format.type) and "SUB" not in str(p.placeholder_format.type) for p in lay.placeholders):
        tree = lay.shapes._spTree
        nid = max([int(v) for v in tree.xpath(".//@id") if str(v).isdigit()] + [1]) + 1
        tree.append(parse_xml(
            '<p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
            'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
            f'<p:nvSpPr><p:cNvPr id="{nid}" name="Title"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>'
            '<p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr/>'
            '<p:txBody><a:bodyPr><a:noAutofit/></a:bodyPr><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>'))
        print(f'  layout "{lay.name}" had no title placeholder: one was added')
    if art:
        print(f'  template: layout "{lay.name}" with its art. The master\'s background and logos show on every plain '
              "slide, so the deck theme (paper, ink) has to suit them: make the theme from the client's colours "
              "with make_theme.py")
    return prs, lay


def first_family(css, default):
    f = (css or "").split(",")[0].strip().strip("'\"")
    return f or default


def build_native(deck, sections, tmp_out, a, tmp):
    """Write the native PPTX to tmp_out. Returns the Ctx (checks, stats, fonts)."""
    import pptx_native as N
    from pptx_measure import measure

    data = measure(deck)
    slides = data["slides"]
    theme_path = deck.parent / "assets" / "theme.json"
    theme = json.loads(theme_path.read_text(encoding="utf-8")) if theme_path.exists() else None
    sans = first_family(theme and theme["fonts"].get("sans"), "Sarabun")
    mono = first_family(theme and theme["fonts"].get("mono"), "Consolas")
    paper = (theme or {}).get("colors", {}).get("paper") or (data.get("paper") or {}).get("c") or "#FFFFFF"
    def kind_of(sd):
        cls = sd["cls"].split()
        return "cover" if "cover" in cls else ("section" if "section" in cls else "content")

    first_bg = {}
    for sd in slides:
        if sd.get("bg"):
            first_bg.setdefault(kind_of(sd), sd["bg"]["c"])
    if a.template:
        prs, lay = open_template(a.template, a.layout, getattr(a, "template_art", False))
        layouts = {"cover": lay, "section": lay, "content": lay}
        f = min(prs.slide_width / (1920 * N.EMU), prs.slide_height / (1080 * N.EMU))
        ox = (prs.slide_width / N.EMU - 1920 * f) / 2
        oy = (prs.slide_height / N.EMU - 1080 * f) / 2
        ctx = N.Ctx(prs, f, ox, oy, None, sans, mono, paper)
        ctx.template = True
    else:
        prs, layouts, scheme = new_presentation(theme, sans, mono, first_bg.get("cover"), first_bg.get("section"))
        ctx = N.Ctx(prs, 1.0, 0.0, 0.0, scheme, sans, mono, paper)
    shots = {}

    def crop(n, r):
        if n not in shots:
            shots[n] = Path(tmp) / f"shot-{n:02d}.png"
            render(deck, n, shots[n])
        im = Image.open(shots[n])
        k = im.width / 1920
        box = (max(0, int(r["x"] * k)), max(0, int(r["y"] * k)), min(im.width, int(round((r["x"] + r["w"]) * k))),
               min(im.height, int(round((r["y"] + r["h"]) * k))))
        if box[2] <= box[0] or box[3] <= box[1]:
            return None
        out = Path(tmp) / f"crop-{n:02d}-{len(list(Path(tmp).glob('crop-*.png')))}.png"
        im.crop(box).save(out)
        return out

    ctx.crop = crop
    with_notes = 0
    for sd, sec in zip(slides, sections):
        kind = kind_of(sd)
        layout = layouts[kind]
        slide = prs.slides.add_slide(layout)
        for ph in list(slide.placeholders):
            if ph._element is not (slide.shapes.title._element if slide.shapes.title is not None else None):
                ph._element.getparent().remove(ph._element)
        bg = (sd.get("bg") or {}).get("c")
        if a.template and not getattr(a, "template_art", False):
            # the template gives master, layouts, theme and the title placeholder; the slide looks like the HTML
            slide._element.set("showMasterSp", "0")
            set_bg(slide._element, bg or paper)
        elif a.template:
            if bg and bg.upper() != paper.upper():       # cover the client's master art on coloured slides
                tree = slide.shapes._spTree
                full = dict(x=-ox / f, y=-oy / f, w=prs.slide_width / N.EMU / f, h=prs.slide_height / N.EMU / f)
                ctx.slide = slide
                tree.insert(2, N.sp(ctx, "Background", full, N.geom(ctx, full), ctx.fill(bg), "<a:ln><a:noFill/></a:ln>"))   # under the title
        elif bg and bg.upper() != (first_bg.get(kind) if kind != "content" else paper or "").upper():
            set_bg(slide._element, bg)
        N.emit_slide(ctx, slide, sd, None if a.template else layout)
        if not a.no_notes and add_notes(slide, sec):
            with_notes += 1
        print(f"  slide {sd['n']}/{len(slides)}", end="\r")
    if with_notes:                                 # notes pages use the deck font too (no stray theme font in the file)
        try:
            tp = prs.notes_master.part.part_related_by(RT.THEME)
            new = _theme_fonts(tp.blob.decode("utf-8"), sans).encode("utf-8")
            if hasattr(tp, "_element"):            # python-pptx keeps this theme as parsed XML
                tp._element = parse_xml(new)
            else:
                tp._blob = new
            # python-pptx does not list the notes master in presentation.xml; without the entry
            # PowerPoint makes a notes master of its own (and brings its default theme font along)
            pres = prs.part._element
            if not pres.xpath("./p:notesMasterIdLst"):
                rid = next(r.rId for r in prs.part.rels.values() if r.reltype == RT.NOTES_MASTER)
                lst = parse_xml('<p:notesMasterIdLst xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
                                'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
                                f'<p:notesMasterId r:id="{rid}"/></p:notesMasterIdLst>')
                pres.xpath("./p:sldMasterIdLst")[0].addnext(lst)
        except Exception as e:  # noqa: BLE001
            ctx.warnings.append(f"notes master font not set ({e})")
    save(prs, tmp_out)
    ctx.with_notes = with_notes
    ctx.n_slides = len(slides)
    return ctx


def embedded_fonts(pptx):
    """Typefaces embedded in a .pptx (PowerPoint lists them in presentation.xml)."""
    import zipfile
    try:
        with zipfile.ZipFile(pptx) as z:
            x = z.read("ppt/presentation.xml").decode("utf-8", "replace")
    except (OSError, KeyError, zipfile.BadZipFile):
        return []
    return re.findall(r'<p:embeddedFont>\s*<p:font[^>]*typeface="([^"]+)"', x)


def report_stats(ctx):
    st = dict(ctx.stats)
    parts = [f"title placeholder {st.pop('title placeholder', 0)}", f"text box {st.pop('text box', 0)}",
             f"shape {st.pop('shape', 0)} ({st.pop('shape with text', 0)} holding text)"]
    order = ["line", "table", "picture", "logo on layout", "diagram group", "diagram node", "connector", "glued connector",
             "freeform connector", "native chart", "diagram picture"]
    parts += [f"{k} {st.pop(k)}" for k in order if st.get(k)]
    parts += [f"{k} {v}" for k, v in sorted(st.items())]
    print("  objects: " + ", ".join(parts))


def verify(ctx, res):
    import ppt_app
    lines, grew, over, matched, moved = ppt_app.compare(ctx.checks, res.get("shapes") or [])
    print(f"verify: {matched} of {len(ctx.checks)} text frames compared with PowerPoint: "
          f"{grew} with more lines than in Chrome, {over} overflowing, {moved} breaking at another place")
    for line in lines:
        print(line)
    return over


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("deck")
    ap.add_argument("-o", "--output")
    ap.add_argument("--picture", action="store_true", help="one picture per slide (the old output)")
    ap.add_argument("--no-notes", action="store_true", help="leave speaker notes out")
    ap.add_argument("--template", help="client .pptx whose master and layout to use")
    ap.add_argument("--layout", help='layout name inside --template (default: the first one with a title)')
    ap.add_argument("--template-art", action="store_true",
                    help="with --template: keep the master's own background and logos on the slides")
    ap.add_argument("--no-embed", action="store_true", help="do not re-save through PowerPoint with embedded fonts")
    ap.add_argument("--verify", action="store_true", help="compare line counts with PowerPoint; exit 1 on overflow")
    ap.add_argument("--png", metavar="DIR", help="with PowerPoint: export every slide of the PPTX to DIR/slide-NN.png")
    a = ap.parse_args()

    deck = Path(a.deck).resolve()
    src = deck.read_text(encoding="utf-8")
    sections = re.findall(r'<section class="slide\b.*?</section>', src, re.S)
    out = Path(a.output).resolve() if a.output else deck.with_suffix(".pptx")
    if a.picture:
        build_picture(deck, sections, out, notes=not a.no_notes)
        return 0

    import ppt_app
    with tempfile.TemporaryDirectory() as tmp:
        built = Path(tmp) / "native.pptx"
        ctx = build_native(deck, sections, built, a, tmp)
        have_ppt = ppt_app.available()
        embed = have_ppt and not a.no_embed
        try:                                           # is the target open in PowerPoint?
            if out.exists():
                with open(out, "r+b"):
                    pass
        except PermissionError:
            raise SystemExit(f"cannot write {out.name}: it is open in PowerPoint. Close it and run again.")
        res, embedded = None, False
        if have_ppt and (embed or a.verify or a.png):
            font_dir = deck.parent / "assets" / "fonts"
            if not list(font_dir.glob("*.ttf")):
                font_dir = HERE.parent / "assets" / "fonts"
            for fam in sorted({f.split(" ")[0] for f in ctx.fonts}):
                if list(font_dir.glob(f"{fam}-*.ttf")):
                    print("  " + ppt_app.install_fonts(font_dir, fam))
            res = ppt_app.run(built, save_as=out if embed else None, embed=embed, measure=a.verify, png_dir=a.png)
            if not res.get("ok"):
                print(f"  PowerPoint step failed: {res.get('error')}")
                res = None
            else:
                embedded = bool(res.get("saved")) and sys.platform == "win32"
        if not (res and res.get("saved")):
            try:
                shutil.copyfile(built, out)
            except PermissionError:
                raise SystemExit(f"cannot write {out.name}: it is open in PowerPoint. Close it and run again.")
        print(f"{out.name}: {ctx.n_slides} slides as native objects, "
              + ("no notes" if a.no_notes else f"{ctx.with_notes} with notes")
              + (f", template {Path(a.template).name}" if a.template else ""))
        report_stats(ctx)
        for w in ctx.warnings:
            print("  note: " + w)
        fams = ", ".join(sorted(ctx.fonts))
        got = embedded_fonts(out)
        if embedded and got:
            print(f"  fonts: embedded by PowerPoint ({', '.join(got)})")
        elif embedded:
            print(f"  fonts: {fams}; PowerPoint saved the file but embedded none (are they installed?)")
        elif a.no_embed:
            print(f"  fonts: {fams}; not embedded (--no-embed)")
        elif have_ppt and sys.platform == "darwin":
            print(f"  fonts: {fams}; NOT embedded (PowerPoint for Mac cannot be told to embed fonts from a script). "
                  "To embed: open the file, PowerPoint > Settings > Save > Embed fonts in the file, then save")
        else:
            print(f"  fonts: {fams}; NOT embedded (no PowerPoint here). On the presenting computer install the fonts, "
                  "or open the file in PowerPoint and save with File > Options > Save > Embed fonts in the file")
        rc = 0
        if a.verify or a.png:
            if not have_ppt:
                print("verify: skipped, PowerPoint is not installed on this machine (line counts and PNG export need it)")
            elif res is None:
                print("verify: skipped, PowerPoint could not be driven")
            else:
                if a.verify and res.get("shapes") is not None:
                    rc = 1 if verify(ctx, res) else 0
                elif a.verify:
                    print("verify: line counts are not available on this system" + (f" ({res.get('note')})" if res.get("note") else ""))
                if a.png:
                    print(f"  PowerPoint render: {res.get('slides')} slides -> {a.png}")
        return rc


if __name__ == "__main__":
    sys.exit(main())
