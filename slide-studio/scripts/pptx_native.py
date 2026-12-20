"""Write the display list from pptx_measure.py as native PowerPoint objects (used by build_pptx.py).

1 CSS px = 1 pt = 12700 EMU on a 20 x 11.25 in slide, so font sizes, line heights and paddings go
over unscaled (with a --template of another size everything is scaled by one factor).

  box    -> rectangle / rounded rectangle / ellipse / freeform, text inside when the box holds text
  text   -> text box at the measured place: exact line spacing, no autofit, PowerPoint wraps
  table  -> a real table (cell fills, borders, margins)
  svg    -> dg-spec inside: grouped shapes, glued connectors, native charts; otherwise a picture
  title  -> the layout's title placeholder
"""
import copy
import json
import math
import re
from pathlib import Path
from urllib.parse import unquote, urlparse

from pptx.oxml import parse_xml
from pptx.util import Emu

EMU = 12700
NS = ('xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
      'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"')
GENERIC = {"sans-serif", "serif", "system-ui", "ui-sans-serif", "-apple-system", "blinkmacsystemfont"}
MONO_GENERIC = {"monospace", "ui-monospace"}

# hint (tag.class, parent) -> shape name; first match wins
NAMES = [
    (r"\.prog$", r"^span", "Section chip"), (r"", r"\.kicker", "Kicker"), (r"", r"\.lead", "Lead"),
    (r"", r"\.lbl", "Takeaway label"), (r"", r"\.take", "Takeaway"), (r"", r"\.card", "Card"),
    (r"", r"\.num", "Number"), (r"", r"\.tag", "Tag"), (r"\.kpis$", r"", "KPI tile"), (r"\.phases$", r"", "Phase"),
    (r"\.compare$", r"", "Option"), (r"\.opts$", r"", "Option"), (r"\.steps$", r"^li::", "Step number"),
    (r"\.steps$", r"^li", "Step"), (r"\.ck$", r"^li::", "Check box"), (r"\.ck$", r"^li", "Check item"),
    (r"\.msgs$", r"^li::", "Message number"), (r"\.msgs$", r"^li", "Key message"), (r"\.agenda$", r"", "Agenda"),
    (r"", r"\.pg", "Page number"), (r"\.foot$", r"", "Footer text"), (r"", r"^hr", "Title rule"),
    (r"", r"^section.*::after", "Footer rule"), (r"", r"^section", "Slide band"), (r"", r"\.course", "Eyebrow"),
    (r"", r"\.sub$", "Subtitle"), (r"", r"\.meta", "Cover meta"), (r"\.meta$", r"", "Cover meta text"),
    (r"", r"\.no$", "Section number"), (r"", r"\.ref", "Reference"), (r"", r"\.quote", "Quote"),
    (r"", r"\.mode", "Mode label"), (r"", r"\.out", "Output box"), (r"", r"\.meter", "Target bar"),
    (r"\.meter", r"", "Target bar part"), (r"\.principles$", r"", "Principle"), (r"", r"\.rag", "Status"),
    (r"", r"^h[3-6]", "Heading"), (r"", r"^(li|ul|ol)", "List"), (r"", r"^(p|span|div|b)", "Text"),
]


def esc(t):
    return (t.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;"))


def parse_color(c):
    """'#RRGGBB' / 'rgba(r,g,b,a)' / 'none' -> (hex, alpha) or None."""
    if not c or c == "none" or c == "transparent":
        return None
    c = c.strip()
    if c.startswith("#"):
        h = c[1:]
        if len(h) == 3:
            h = "".join(ch * 2 for ch in h)
        return "#" + h.upper(), 1.0
    m = re.match(r"rgba?\(([^)]+)\)", c)
    if m:
        p = [float(v) for v in re.split(r"[ ,/]+", m.group(1).strip())]
        a = p[3] if len(p) > 3 else 1.0
        return "#%02X%02X%02X" % tuple(int(round(v)) for v in p[:3]), a
    return None


def blend(c, over):
    """Flatten a colour with alpha onto an opaque one -> '#RRGGBB'."""
    pc = parse_color(c)
    if not pc:
        return None
    h, a = pc
    if a >= 0.999:
        return h
    o = parse_color(over)[0]
    mix = [int(round(int(h[i:i + 2], 16) * a + int(o[i:i + 2], 16) * (1 - a))) for i in (1, 3, 5)]
    return "#%02X%02X%02X" % tuple(mix)


class Ctx:
    """State of one build: scale, theme colour slots, fonts, the checks the verify step compares."""

    def __init__(self, prs, scale=1.0, ox=0.0, oy=0.0, scheme=None, sans="Sarabun", mono="Consolas", paper="#FFFFFF"):
        self.prs, self.f, self.ox, self.oy = prs, scale, ox, oy
        self.scheme = {k.upper(): v for k, v in (scheme or {}).items()}
        self.sans, self.mono, self.paper = sans, mono, paper
        self.checks = []          # [{slide, name, lines, wrap, deco, kind}]
        self.stats = {}           # shape kind -> count
        self.fonts = set()
        self.slide = None
        self.slide_no = 0
        self.names = {}
        self.crop = None          # callable(slide_no, rect) -> png path, set by the builder
        self.layout_logos = {}
        self.template = False
        self.warnings = []

    # -- units
    def E(self, px):
        return int(round(px * EMU * self.f))

    def X(self, px):
        return int(round((px * self.f + self.ox) * EMU))

    def Y(self, px):
        return int(round((px * self.f + self.oy) * EMU))

    def count(self, kind, n=1):
        self.stats[kind] = self.stats.get(kind, 0) + n

    def name(self, base):
        k = self.names.get(base, 0) + 1
        self.names[base] = k
        return base if k == 1 else f"{base} {k}"

    def nid(self):
        return self.slide.shapes._next_shape_id

    # -- colours
    def clr(self, hex_, a=1.0):
        inner = f'<a:alpha val="{int(round(a * 100000))}"/>' if a < 0.999 else ""
        slot = self.scheme.get(hex_.upper())
        if slot:
            return f'<a:schemeClr val="{slot}">{inner}</a:schemeClr>'
        return f'<a:srgbClr val="{hex_.lstrip("#").upper()}">{inner}</a:srgbClr>'

    def fill(self, hex_, a=1.0):
        return "<a:noFill/>" if not hex_ else f"<a:solidFill>{self.clr(hex_, a)}</a:solidFill>"

    def ln(self, w_px, hex_, a=1.0, dash=None, head=False, scale=1.0):
        if not hex_ or not w_px:
            return "<a:ln><a:noFill/></a:ln>"
        d = {"dashed": "dash", "dotted": "sysDot", "dash": "dash", "sysDash": "sysDash"}.get(dash)
        return (f'<a:ln w="{max(1, int(round(w_px * scale * EMU * self.f)))}" cap="flat">{self.fill(hex_, a)}'
                + (f'<a:prstDash val="{d}"/>' if d else "") + '<a:miter lim="800000"/>'
                + ('<a:tailEnd type="triangle" w="lg" len="lg"/>' if head else "") + "</a:ln>")

    # -- fonts
    def face(self, fam, weight):
        """CSS family + weight -> (PowerPoint typeface, bold)."""
        f = (fam or "").strip().strip("'\"")
        low = f.lower()
        if low in GENERIC or not f:
            f = self.sans
        elif low in MONO_GENERIC:
            f = self.mono
        bold = weight >= 600
        if f.lower() == "sarabun":
            if weight == 600:
                f, bold = "Sarabun SemiBold", False
            elif weight <= 300:
                f, bold = "Sarabun Light", False
        self.fonts.add(f)
        return f, bold


# ---------------------------------------------------------------- text
def yfix(sz, lh, fam="Sarabun", base=None):
    """px to add to the top of a text frame so its first baseline lands where Chrome put it.

    Chrome centres the font's content area in the line box; PowerPoint, with exact line spacing,
    puts the baseline at a fixed share of the spacing. Measured on PowerPoint renders (text at
    14 to 64 px, line height 1.0 to 2.2): Sarabun follows two straight lines that meet at its
    natural height (1.3 em); other fonts sit close to 0.75 x spacing below the top of the line."""
    if not lh or not sz:
        return 0.0
    if (fam or "").lower().startswith("sarabun"):
        d = 0.278 * lh - 0.455 * sz if lh >= 1.3 * sz else 0.104 * lh - 0.229 * sz
        return -d
    if base is None:
        base = 0.5 * lh + 0.36 * sz
    return base - 0.75 * lh


def slack_for(width):
    """Extra width a wrapping text frame gets over Chrome's box. PowerPoint sets Sarabun within
    about 0.2 % of Chrome's widths, so a little is enough to stop a line that just fitted from
    wrapping; more would let PowerPoint keep a word on a line where Chrome had moved it down."""
    return min(max(0.003 * width, 1.5), 5.0)


def p_fix(p):
    """yfix for a measured paragraph."""
    runs = [r for r in p["runs"] if "s" in r and not r.get("dot")]
    if not runs:
        return 0.0
    big = max(runs, key=lambda r: r.get("sz", 0))
    return yfix(big.get("sz", 0), p.get("lh") or 0, big.get("f"), p.get("base"))


def text_inset(r, rad):
    """How far PowerPoint's own text rectangle sits inside the shape (rounded rectangle, ellipse)."""
    m = min(r["w"], r["h"])
    if m <= 0:
        return 0.0, 0.0
    if rad >= m / 2 - 0.5 and abs(r["w"] - r["h"]) < 1.0:
        return 0.14645 * r["w"], 0.14645 * r["h"]
    if rad > 0.5:
        i = 0.29289 * min(rad, m / 2)
        return i, i
    return 0.0, 0.0


def rpr(ctx, run, tag="a:rPr", extra=""):
    face, bold = ctx.face(run.get("f"), run.get("w", 400))
    sz = max(100, int(round(run.get("sz", 18) * ctx.f * 100)))
    if run.get("dot"):                       # status dot: a round glyph as wide as the CSS dot
        face, bold = "Arial", False
        sz = max(100, int(round(run["dot"] / 0.47 * ctx.f * 100)))
    at = f' lang="th-TH" altLang="en-US" sz="{sz}" b="{1 if bold else 0}"'''

    if run.get("i"):
        at += ' i="1"'
    if run.get("u"):
        at += ' u="sng"'
    if run.get("ls"):
        at += f' spc="{int(round(run["ls"] * ctx.f * 100))}"'
    hl = f"<a:highlight>{ctx.clr(run['hl'])}</a:highlight>" if run.get("hl") else ""
    return (f'<{tag}{at} dirty="0">{ctx.fill(run.get("c", "#000000"), run.get("a", 1.0))}{hl}'
            f'<a:latin typeface="{esc(face)}"/><a:ea typeface="{esc(face)}"/><a:cs typeface="{esc(face)}"/>{extra}</{tag}>')


def para_xml(ctx, p, algn=None, mar_l=0.0, spc_bef=0.0, field=False):
    runs = p["runs"]
    lh = p.get("lh") or 0
    ppr_at = f' algn="{algn or p.get("algn", "l")}"'
    bullet = "<a:buNone/>"
    b = p.get("bullet")
    indent = 0.0
    if b:
        fs = p.get("fs") or next((r["sz"] for r in runs if "sz" in r), 20)
        indent = -min(mar_l, round(fs * 0.85)) if mar_l > 0 else 0
        col = f"<a:buClr>{ctx.clr(b['c'])}</a:buClr>" if b.get("c") else ""
        if b.get("num"):
            bullet = f'{col}<a:buFont typeface="+mj-lt"/><a:buAutoNum type="arabicPeriod" startAt="{b["num"]}"/>'
        else:
            bullet = f'{col}<a:buSzPct val="125000"/><a:buFont typeface="Arial"/><a:buChar char="&#8226;"/>'
    if mar_l or indent:
        ppr_at += f' marL="{ctx.E(mar_l)}" indent="{ctx.E(indent)}"'
    spacing = f'<a:lnSpc><a:spcPts val="{int(round(lh * ctx.f * 100))}"/></a:lnSpc>' if lh else ""
    spacing += f'<a:spcBef><a:spcPts val="{max(0, int(round(spc_bef * ctx.f * 100)))}"/></a:spcBef>'
    spacing += '<a:spcAft><a:spcPts val="0"/></a:spcAft>'
    body = ""
    first = next((r for r in runs if "s" in r), {"sz": 18})
    for r in runs:
        if r.get("br"):
            body += f"<a:br>{rpr(ctx, first)}</a:br>"
            continue
        m = re.match(r"^(.*?)(\d+)(\s*/\s*\d+)$", r["s"]) if field else None
        if m:
            if m.group(1):
                body += f"<a:r>{rpr(ctx, r)}<a:t>{esc(m.group(1))}</a:t></a:r>"
            body += (f'<a:fld id="{{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}}" type="slidenum">{rpr(ctx, r)}'
                     f"<a:t>{m.group(2)}</a:t></a:fld>")
            body += f"<a:r>{rpr(ctx, r)}<a:t>{esc(m.group(3))}</a:t></a:r>"
        else:
            body += f"<a:r>{rpr(ctx, r)}<a:t>{esc(r['s'])}</a:t></a:r>"
    return f"<a:p><a:pPr{ppr_at}>{spacing}{bullet}</a:pPr>{body}{rpr(ctx, first, 'a:endParaRPr')}</a:p>"


def body_xml(ctx, paras_xml, wrap="square", ins=(0, 0, 0, 0), anchor="t", tag="p:txBody"):
    l, t, r, b = (ctx.E(v) for v in ins)
    paras_xml = paras_xml or "<a:p/>"         # a body with no paragraph makes PowerPoint ask to repair the file
    return (f'<{tag}><a:bodyPr wrap="{wrap}" lIns="{l}" tIns="{t}" rIns="{r}" bIns="{b}" anchor="{anchor}" '
            f'rtlCol="0"><a:noAutofit/></a:bodyPr><a:lstStyle/>{paras_xml}</{tag}>')


def layout_text(ctx, text, shape_rect, has_shape, rad=0.0):
    """Where the text goes relative to its shape. Returns dict(rect, ins, anchor, wrap, paras_xml, lines)."""
    paras = text["paras"]
    p0 = paras[0]
    cb = text["cb"]
    fl, fr = cb["x"], cb["x"] + cb["w"]
    single = len(paras) == 1
    algn = p0.get("algn", "l")
    one_line = single and p0.get("lines", 1) == 1
    mid = bool(text.get("mid"))
    if mid:
        algn = "ctr"
    elif text.get("flex") and one_line and "inkL" in p0:
        lg, rg = p0["inkL"] - fl, fr - p0["inkR"]
        if algn == "l":
            if lg > 0.75 and abs(lg - rg) < 1.5:
                algn = "ctr"
            elif lg > 1.5 and rg < 0.75:
                algn = "r"
            elif lg > 0.75:
                fl = p0["inkL"]
    inkw = (p0.get("inkR", 0) - p0.get("inkL", 0)) if "inkL" in p0 else 0
    wrap_none = mid or (one_line and (p0.get("nowrap") or text.get("loose") or inkw >= (fr - fl) - 1.5
                                      or (algn == "ctr" and text.get("flex"))))
    sx, sy, sw, sh = (shape_rect[k] for k in ("x", "y", "w", "h"))
    # text is always anchored to the top at its measured place: PowerPoint centres a block with
    # exact line spacing by a height of its own, which would move it by a pixel or two
    top0 = p0.get("top", sy + (sh - (p0.get("lh") or 0)) / 2)
    bot = paras[-1].get("bottom", top0 + (p0.get("lh") or 0))
    fix = p_fix(p0)
    slack = 0.0 if wrap_none else slack_for(fr - fl)
    bul = 0.0
    if any(p.get("bullet") for p in paras):
        need = max(round((p.get("fs") or 20) * 0.85) - (p.get("l", fl) - fl) for p in paras if p.get("bullet"))
        bul = max(0.0, need)
    if has_shape:
        lpad, rpad = max(0.0, fl - sx - bul), max(0.0, sx + sw - fr)
        if slack:
            if algn == "l":
                rpad = max(0.0, rpad - slack)
            elif algn == "r":
                lpad = max(0.0, lpad - slack)
            else:
                d = min(lpad, rpad, slack / 2)
                lpad, rpad = lpad - d, rpad - d
        if wrap_none and algn == "l" and abs(lpad - rpad) < 1.5:
            algn = "ctr"                      # a chip that hugs its label: keep the label centred
        tg, bg = top0 - sy, sy + sh - bot
        ix, iy = text_inset(shape_rect, rad)
        anchor, tins, bins = "t", tg + fix - iy, -iy
        rect = dict(shape_rect)
        frame_l = sx + lpad
        ins = (lpad - ix, tins, rpad - ix, bins)
    else:
        x0, x1 = fl - bul, fr
        if slack:
            if algn == "l":
                x1 = min(x1 + slack, max(x1, 1920.0 - 2))
            elif algn == "r":
                x0 = max(x0 - slack, min(x0, 2.0))
            else:
                x0, x1 = x0 - slack / 2, x1 + slack / 2
        rect = dict(x=x0, y=top0 + fix, w=max(x1 - x0, 1.0), h=max(bot - top0, 1.0))
        ins, anchor, frame_l = (0, 0, 0, 0), "t", x0
    xml, prev_bottom, prev_fix = "", None, 0.0
    for p in paras:
        mar = 0.0 if (single and not p.get("bullet")) else max(0.0, p.get("l", frame_l) - frame_l)
        if p.get("bullet") and mar < 1:
            mar = round((p.get("fs") or 20) * 0.85)
        pf = p_fix(p)
        bef = 0.0 if prev_bottom is None else p.get("top", 0) - prev_bottom + pf - prev_fix
        xml += para_xml(ctx, p, algn if single else None, mar, bef, field=bool(text.get("field")))
        prev_bottom, prev_fix = p.get("bottom"), pf
    return dict(rect=rect, ins=ins, anchor=anchor, wrap="none" if wrap_none else "square", xml=xml,
                lines=sum(p.get("lines", 1) for p in paras), starts=[t for p in paras for t in p.get("starts", [])])


# ---------------------------------------------------------------- shapes
def xfrm(ctx, r, rot=0, flip_h=False, flip_v=False, tag="a:xfrm"):
    at = (f' rot="{rot}"' if rot else "") + (' flipH="1"' if flip_h else "") + (' flipV="1"' if flip_v else "")
    return (f'<{tag}{at}><a:off x="{ctx.X(r["x"])}" y="{ctx.Y(r["y"])}"/>'
            f'<a:ext cx="{max(0, ctx.E(r["w"]))}" cy="{max(0, ctx.E(r["h"]))}"/></{tag}>')


def geom(ctx, r, rad=0.0, pts=None):
    if pts:
        w, h = max(1, ctx.E(r["w"])), max(1, ctx.E(r["h"]))
        path = "".join(f'<a:{"moveTo" if i == 0 else "lnTo"}><a:pt x="{ctx.E(x)}" y="{ctx.E(y)}"/></a:{"moveTo" if i == 0 else "lnTo"}>'
                       for i, (x, y) in enumerate(pts))
        return (f'<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/>'
                f'<a:pathLst><a:path w="{w}" h="{h}">{path}<a:close/></a:path></a:pathLst></a:custGeom>')
    m = min(r["w"], r["h"])
    if rad >= m / 2 - 0.5 and abs(r["w"] - r["h"]) < 1.0 and m > 0:
        return '<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>'
    if rad > 0.5 and m > 0:
        adj = min(50000, int(round(rad / m * 100000)))
        return f'<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val {adj}"/></a:avLst></a:prstGeom>'
    return '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'


def sp(ctx, name, r, geom_xml, fill_xml, ln_xml, body="", txbox=False, descr=""):
    d = f' descr="{esc(descr)}"' if descr else ""
    tb = ' txBox="1"' if txbox else ""
    return parse_xml(
        f'<p:sp {NS}><p:nvSpPr><p:cNvPr id="{ctx.nid()}" name="{esc(name)}"{d}/><p:cNvSpPr{tb}/>'
        f'<p:nvPr/></p:nvSpPr><p:spPr>{xfrm(ctx, r)}{geom_xml}{fill_xml}{ln_xml}</p:spPr>{body}</p:sp>')


def line_shape(ctx, name, x1, y1, x2, y2, ln_xml, st=None, end=None):
    r = dict(x=min(x1, x2), y=min(y1, y2), w=abs(x2 - x1), h=abs(y2 - y1))
    glue = (f'<a:stCxn id="{st[0]}" idx="{st[1]}"/>' if st else "") + (f'<a:endCxn id="{end[0]}" idx="{end[1]}"/>' if end else "")
    return parse_xml(
        f'<p:cxnSp {NS}><p:nvCxnSpPr><p:cNvPr id="{ctx.nid()}" name="{esc(name)}"/><p:cNvCxnSpPr>{glue}</p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr>'
        f'<p:spPr>{xfrm(ctx, r, 0, x2 < x1, y2 < y1)}<a:prstGeom prst="line"><a:avLst/></a:prstGeom>{ln_xml}</p:spPr></p:cxnSp>')


def pic(ctx, part, parent, name, path, r, descr=""):
    _, rid = part.get_or_add_image_part(str(path))
    el = parse_xml(
        f'<p:pic {NS}><p:nvPicPr><p:cNvPr id="{_next_id(parent)}" name="{esc(name)}" descr="{esc(descr)}"/>'
        f'<p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>'
        f'<p:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
        f'<p:spPr>{xfrm(ctx, r)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>')
    parent.append(el)
    return el


def _next_id(tree):
    root = tree
    while root.getparent() is not None and not root.tag.endswith("}cSld"):
        root = root.getparent()
    ids = [int(v) for v in root.xpath(".//@id") if str(v).isdigit()]
    return max(ids + [1]) + 1


def nice_name(op):
    hint, ph = op.get("hint", ""), op.get("ph", "")
    if op.get("title"):
        return "Title"
    for par, own, name in NAMES:
        if re.search(par, ph) and re.search(own, hint):
            return name
    return "Text" if op.get("text") else "Box"


def url_path(css_url):
    m = re.search(r'url\("?([^")]+)"?\)', css_url or "") or re.match(r"(file:.+)", css_url or "")
    if not m:
        return None
    u = urlparse(m.group(1))
    if u.scheme != "file":
        return None
    p = unquote(u.path)
    if re.match(r"^/[A-Za-z]:", p):
        p = p[1:]
    p = Path(p)
    return p if p.exists() else None


def image_size(path):
    if Path(path).suffix.lower() == ".svg":
        head = Path(path).read_text(encoding="utf-8", errors="replace")[:4000]
        m = re.search(r'viewBox="[\d.\-]+[ ,]+[\d.\-]+[ ,]+([\d.]+)[ ,]+([\d.]+)"', head)
        if not m:
            m = re.search(r'width="([\d.]+)[^"]*"[^>]*height="([\d.]+)', head)
        return (float(m.group(1)), float(m.group(2))) if m else (100.0, 100.0)
    from PIL import Image
    with Image.open(path) as im:
        return im.size


def bg_image_rect(d, r):
    """Place a CSS background image (logo) inside box r: sizes 'auto Npx', 'contain', positions in %."""
    path = url_path(d["img"])
    if not path:
        return None, None
    iw, ih = image_size(path)
    size = d.get("size", "auto")
    m = re.match(r"auto ([\d.]+)px", size)
    if m:
        h = float(m.group(1)); w = h * iw / ih
    elif size == "contain":
        k = min(r["w"] / iw, r["h"] / ih); w, h = iw * k, ih * k
    elif size == "cover":
        k = max(r["w"] / iw, r["h"] / ih); w, h = iw * k, ih * k
    else:
        m = re.match(r"([\d.]+)px(?: ([\d.]+)px)?", size)
        w = float(m.group(1)) if m else iw
        h = float(m.group(2)) if m and m.group(2) else w * ih / iw
    pos = re.findall(r"([\d.]+)%", d.get("pos", "0% 0%")) + ["0", "0"]
    px_, py_ = float(pos[0]) / 100, float(pos[1]) / 100
    return path, dict(x=r["x"] + (r["w"] - w) * px_, y=r["y"] + (r["h"] - h) * py_, w=w, h=h)


def emit_box(ctx, tree, op, layout_tree=None, layout_part=None):
    d = op.get("deco") or {}
    r = op["r"]
    text = op.get("text")
    base = nice_name(op)
    sides = d.get("sides") or [None] * 4
    bg = d.get("bg")
    rad = d.get("rad", 0) or 0
    present = [s for s in sides if s]
    uniform = len(present) == 4 and all((s["w"], s["c"], s["s"]) == (present[0]["w"], present[0]["c"], present[0]["s"]) for s in present)
    made = None
    body = ""
    info = None

    def text_body(shape_rect, rad_=0.0):
        nonlocal info
        info = layout_text(ctx, text, shape_rect, True, rad_)
        return body_xml(ctx, info["xml"], info["wrap"], info["ins"], info["anchor"])

    if d.get("bgi"):
        path, pr = bg_image_rect(d["bgi"], r)
        footer = "foot" in (op.get("hint", "") + op.get("ph", "")) or ".pg" in op.get("hint", "")
        key = (id(layout_tree), round(pr["x"]), round(pr["y"])) if path else None
        on_layout = bool(path) and footer and layout_tree is not None    # same logo on every slide: it lives on the layout
        if on_layout and key in ctx.layout_logos:
            path = None
        elif path and path.suffix.lower() == ".svg":     # PowerPoint gets an SVG logo as a cut from the slide render
            path = ctx.crop(ctx.slide_no, pr) if ctx.crop else None
            if not path:
                ctx.warnings.append(f"slide {ctx.slide_no}: SVG image left out ({op.get('hint')})")
        if path and on_layout:
            ctx.layout_logos[key] = pic(ctx, layout_part, layout_tree, "Logo", path, pr, "logo")
            ctx.count("logo on layout")
        elif path:
            pic(ctx, ctx.slide.part, tree, ctx.name("Logo" if footer else "Picture"), path, pr, "logo" if footer else "")
            ctx.count("picture")
    name = None
    if d.get("clip") and bg:
        name = ctx.name(base)
        body = text_body(r) if text else ""
        made = sp(ctx, name, r, geom(ctx, r, pts=d["clip"]), ctx.fill(bg["c"], bg["a"]), "<a:ln><a:noFill/></a:ln>", body)
        tree.append(made); ctx.count("shape"); ctx.count("freeform shape")
    elif uniform:
        s = present[0]
        ir = dict(x=r["x"] + s["w"] / 2, y=r["y"] + s["w"] / 2, w=r["w"] - s["w"], h=r["h"] - s["w"])
        name = ctx.name(base)
        body = text_body(ir, max(0, rad - s["w"] / 2)) if text else ""
        made = sp(ctx, name, ir, geom(ctx, ir, max(0, rad - s["w"] / 2)), ctx.fill(bg["c"], bg["a"]) if bg else "<a:noFill/>",
                  ctx.ln(s["w"], s["c"], s.get("a", 1), s["s"]), body)
        tree.append(made); ctx.count("shape")
    elif len(present) == 4 and rad > 0.5 and bg and _band(present, sides) is not None:
        k = _band(present, sides)
        thick, thin = sides[k], sides[(k + 1) % 4]
        back = sp(ctx, ctx.name(base + " band"), r, geom(ctx, r, rad), ctx.fill(thick["c"], thick.get("a", 1)), "<a:ln><a:noFill/></a:ln>")
        tree.append(back); ctx.count("shape")
        dt = thick["w"] - thin["w"] / 2
        h2 = thin["w"] / 2
        fr = dict(x=r["x"] + (dt if k == 3 else h2), y=r["y"] + (dt if k == 0 else h2),
                  w=r["w"] - (dt + h2 if k in (1, 3) else thin["w"]), h=r["h"] - (dt + h2 if k in (0, 2) else thin["w"]))
        name = ctx.name(base)
        body = text_body(fr, max(0, rad - thick["w"] / 2)) if text else ""
        made = sp(ctx, name, fr, geom(ctx, fr, max(0, rad - thick["w"] / 2)), ctx.fill(blend_bg(bg, ctx.paper)),
                  ctx.ln(thin["w"], thin["c"], thin.get("a", 1), thin["s"]), body)
        tree.append(made); ctx.count("shape")
    else:
        if bg and not op.get("root"):
            name = ctx.name(base)
            body = text_body(r, rad) if text else ""
            made = sp(ctx, name, r, geom(ctx, r, rad), ctx.fill(bg["c"], bg["a"]), "<a:ln><a:noFill/></a:ln>", body)
            tree.append(made); ctx.count("shape")
        for k, s in enumerate(sides):
            if not s:
                continue
            nm = ctx.name(("Slide band" if op.get("root") else base + " rule") if not base.endswith("rule") else base)
            if s["w"] >= 6:
                br = [dict(x=r["x"], y=r["y"], w=r["w"], h=s["w"]), dict(x=r["x"] + r["w"] - s["w"], y=r["y"], w=s["w"], h=r["h"]),
                      dict(x=r["x"], y=r["y"] + r["h"] - s["w"], w=r["w"], h=s["w"]), dict(x=r["x"], y=r["y"], w=s["w"], h=r["h"])][k]
                tree.append(sp(ctx, nm, br, geom(ctx, br), ctx.fill(s["c"], s.get("a", 1)), "<a:ln><a:noFill/></a:ln>")); ctx.count("shape")
            else:
                h = s["w"] / 2
                x1, y1, x2, y2 = [(r["x"], r["y"] + h, r["x"] + r["w"], r["y"] + h), (r["x"] + r["w"] - h, r["y"], r["x"] + r["w"] - h, r["y"] + r["h"]),
                                  (r["x"], r["y"] + r["h"] - h, r["x"] + r["w"], r["y"] + r["h"] - h), (r["x"] + h, r["y"], r["x"] + h, r["y"] + r["h"])][k]
                tree.append(line_shape(ctx, nm, x1, y1, x2, y2, ctx.ln(s["w"], s["c"], s.get("a", 1), s["s"]))); ctx.count("line")
    if text and made is None:
        info = layout_text(ctx, text, r, False)
        name = ctx.name(base)
        made = sp(ctx, name, info["rect"], geom(ctx, info["rect"]), "<a:noFill/>", "<a:ln><a:noFill/></a:ln>",
                  body_xml(ctx, info["xml"], info["wrap"], info["ins"], info["anchor"]), txbox=True)
        tree.append(made); ctx.count("text box")
        ctx.checks.append(dict(slide=ctx.slide_no, name=name, lines=info["lines"], wrap=info["wrap"], deco=False, kind="text",
                               starts=info["starts"]))
    elif text and info:
        ctx.count("shape with text")
        ctx.checks.append(dict(slide=ctx.slide_no, name=name, lines=info["lines"], wrap=info["wrap"], deco=True, kind="text",
                               starts=info["starts"]))
    return made


def blend_bg(bg, paper):
    return blend(f"rgba({int(bg['c'][1:3], 16)},{int(bg['c'][3:5], 16)},{int(bg['c'][5:7], 16)},{bg['a']})", paper)


def _band(present, sides):
    """Index of the one thicker side when the other three are equal (KPI tile top band), else None."""
    ws = [s["w"] for s in sides]
    for k in range(4):
        others = [sides[j] for j in range(4) if j != k]
        if all((o["w"], o["c"]) == (others[0]["w"], others[0]["c"]) for o in others) and ws[k] > others[0]["w"] + 1.5:
            return k
    return None


def emit_title(ctx, slide, op, data_title):
    """Fill the layout's title placeholder: measured position, fixed size, no autofit."""
    ph = slide.shapes.title
    if ph is None:
        return
    el = ph._element
    for child in list(el):
        if child.tag.endswith("}spPr") or child.tag.endswith("}txBody"):
            el.remove(child)
    if op is None:
        r = dict(x=0, y=-80, w=1200, h=60)
        text = dict(paras=[dict(runs=[dict(s=data_title or f"Slide {ctx.slide_no}", f=ctx.sans, sz=24, w=700, c="#808080")],
                                lines=1, lh=32, top=-80, bottom=-48, algn="l")], cb=r)
        info = layout_text(ctx, text, r, False)
    else:
        info = layout_text(ctx, op["text"], op["r"], False)
        ctx.checks.append(dict(slide=ctx.slide_no, name="Title", lines=info["lines"], wrap=info["wrap"], deco=False, kind="text",
                               starts=info["starts"]))
    el.nvSpPr.cNvPr.set("name", "Title")
    el.append(parse_xml(f'<p:spPr {NS}>{xfrm(ctx, info["rect"])}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>'))
    el.append(parse_xml(body_xml(ctx, info["xml"], info["wrap"], info["ins"], info["anchor"]).replace("<p:txBody>", f"<p:txBody {NS}>", 1)))
    ctx.count("title placeholder")


# ---------------------------------------------------------------- tables
def emit_table(ctx, tree, op):
    rows = op["rows"]
    if not rows:
        return
    edges = sorted({round(c["r"]["x"], 1) for row in rows for c in row["cells"]} | {round(op["r"]["x"] + op["r"]["w"], 1)})
    cols = [edges[0]]
    for e in edges[1:]:
        if e - cols[-1] > 0.75:
            cols.append(e)
    ncol = len(cols) - 1
    if ncol < 1:
        return

    def col_of(x):
        return min(range(len(cols)), key=lambda i: abs(cols[i] - x))

    grid = [[None] * ncol for _ in rows]          # (cell, is_origin)
    for ri, row in enumerate(rows):
        for c in row["cells"]:
            c0 = col_of(c["r"]["x"]); c1 = max(c0 + 1, col_of(c["r"]["x"] + c["r"]["w"]))
            c["_c0"], c["_span"] = c0, c1 - c0
            for rr in range(ri, min(len(rows), ri + c.get("rspan", 1))):
                for cc in range(c0, min(ncol, c1)):
                    grid[rr][cc] = (c, rr == ri and cc == c0, rr == ri)

    def edge(a, b):
        """Border between two cells (border-collapse: the wider one wins)."""
        cand = [s for s in (a, b) if s]
        return max(cand, key=lambda s: s["w"]) if cand else None

    def ln(tag, s):
        if not s:
            return f'<a:{tag} w="0"><a:noFill/></a:{tag}>'
        d = {"dashed": "dash", "dotted": "sysDot"}.get(s["s"])
        return (f'<a:{tag} w="{max(1, ctx.E(s["w"]))}" cap="flat" cmpd="sng" algn="ctr">{ctx.fill(s["c"], s.get("a", 1))}'
                f'<a:prstDash val="{d or "solid"}"/></a:{tag}>')

    name = ctx.name("Table")
    trs = ""
    for ri, row in enumerate(rows):
        tcs = ""
        for ci in range(ncol):
            g = grid[ri][ci]
            if g is None:
                tcs += "<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p/></a:txBody><a:tcPr/></a:tc>"
                continue
            c, origin, first_row = g
            if not origin:
                at = (' hMerge="1"' if ci != c["_c0"] else "") + (' vMerge="1"' if not first_row else "")
                tcs += f"<a:tc{at}><a:txBody><a:bodyPr/><a:lstStyle/><a:p/></a:txBody><a:tcPr/></a:tc>"
                continue
            paras = c.get("paras") or []
            pt, pr_, pb, pl = c["pad"]
            xml, prev, prev_fix = "", None, 0.0
            for p in paras:
                pf = p_fix(p)
                xml += para_xml(ctx, p, None, 0.0, 0.0 if prev is None else p["top"] - prev + pf - prev_fix)
                prev, prev_fix = p["bottom"], pf
            if not paras:
                xml = "<a:p/>"
            top = (paras[0]["top"] - c["r"]["y"] + p_fix(paras[0])) if paras else pt
            slack = slack_for(c["r"]["w"] - pl - pr_)
            algn = paras[0].get("algn", "l") if paras else "l"
            ml, mr = (max(0, pl - slack), pr_) if algn == "r" else ((pl, max(0, pr_ - slack)) if algn == "l" else (max(0, pl - slack / 2), max(0, pr_ - slack / 2)))
            above = grid[ri - 1][ci][0] if ri and grid[ri - 1][ci] else None
            last_r = ri + c.get("rspan", 1) - 1
            below = grid[last_r + 1][ci][0] if last_r + 1 < len(rows) and grid[last_r + 1][ci] else None
            left = grid[ri][ci - 1][0] if ci and grid[ri][ci - 1] else None
            rc_ = ci + c["_span"]
            right = grid[ri][rc_][0] if rc_ < ncol and grid[ri][rc_] else None
            s = c["sides"]
            borders = (ln("lnL", edge(s[3], left and left["sides"][1])) + ln("lnR", edge(s[1], right and right["sides"][3]))
                       + ln("lnT", edge(s[0], above and above["sides"][2])) + ln("lnB", edge(s[2], below and below["sides"][0])))
            fill = ctx.fill(c["bg"]["c"], c["bg"]["a"]) if c.get("bg") else "<a:noFill/>"
            at = (f' gridSpan="{c["_span"]}"' if c["_span"] > 1 else "") + (f' rowSpan="{c["rspan"]}"' if c.get("rspan", 1) > 1 else "")
            tcs += (f'<a:tc{at}><a:txBody><a:bodyPr wrap="square"><a:noAutofit/></a:bodyPr><a:lstStyle/>{xml}</a:txBody>'
                    f'<a:tcPr marL="{ctx.E(ml)}" marR="{ctx.E(mr)}" marT="{ctx.E(max(0, top))}" marB="{ctx.E(max(0, pb - 3))}" anchor="t">'
                    f"{borders}{fill}</a:tcPr></a:tc>")
            if paras:
                span_h = sum(rows[k]["r"]["h"] for k in range(ri, min(len(rows), ri + c.get("rspan", 1))))
                ctx.checks.append(dict(slide=ctx.slide_no, name=name, row=ri + 1, col=ci + 1, lines=sum(p["lines"] for p in paras),
                                       wrap="square", deco=True, kind="cell", h=span_h * ctx.f,
                                       starts=[t for p in paras for t in p.get("starts", [])]))
        trs += f'<a:tr h="{ctx.E(row["r"]["h"])}">{tcs}</a:tr>'
    gridcols = "".join(f'<a:gridCol w="{ctx.E(cols[i + 1] - cols[i])}"/>' for i in range(ncol))
    r = dict(x=cols[0], y=rows[0]["r"]["y"], w=cols[-1] - cols[0], h=sum(row["r"]["h"] for row in rows))
    tree.append(parse_xml(
        f'<p:graphicFrame {NS}><p:nvGraphicFramePr><p:cNvPr id="{ctx.nid()}" name="{esc(name)}"/>'
        f'<p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>'
        f'{xfrm(ctx, r, tag="p:xfrm")}<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">'
        f'<a:tbl><a:tblPr/><a:tblGrid>{gridcols}</a:tblGrid>{trs}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>'))
    ctx.count("table")


# ---------------------------------------------------------------- diagrams
def fit_connector(pts):
    """Preset connector that follows a 2, 3 or 4 point orthogonal path exactly.
    Returns dict(prst, rect, rot, flip_h, flip_v, adj) or None."""
    n = len(pts)
    if n not in (2, 3, 4):
        return None
    (x0, y0), (x1, y1) = pts[0], pts[-1]
    bx, by, bw, bh = min(x0, x1), min(y0, y1), abs(x1 - x0), abs(y1 - y0)
    cx, cy = bx + bw / 2, by + bh / 2
    eps = 0.6
    if n == 2:
        return dict(prst="line", rect=dict(x=bx, y=by, w=bw, h=bh), rot=0, flip_h=x1 < x0, flip_v=y1 < y0, adj=None)
    for rot in (0, 90):
        W, H = (bw, bh) if rot == 0 else (bh, bw)
        for fh in (False, True):
            for fv in (False, True):
                def to_slide(u, v):
                    u2, v2 = (W - u if fh else u) - W / 2, (H - v if fv else v) - H / 2
                    return (cx + u2, cy + v2) if rot == 0 else (cx - v2, cy + u2)

                def to_local(x, y):
                    dx, dy = x - cx, y - cy
                    u2, v2 = (dx, dy) if rot == 0 else (dy, -dx)
                    u, v = u2 + W / 2, v2 + H / 2
                    return (W - u if fh else u), (H - v if fv else v)

                near = lambda a, b: abs(a[0] - b[0]) < eps and abs(a[1] - b[1]) < eps  # noqa: E731
                if not (near(to_slide(0, 0), pts[0]) and near(to_slide(W, H), pts[-1])):
                    continue
                rect = dict(x=cx - W / 2, y=cy - H / 2, w=W, h=H)
                if n == 3:
                    if near(to_slide(W, 0), pts[1]):
                        return dict(prst="bentConnector2", rect=rect, rot=rot * 60000, flip_h=fh, flip_v=fv, adj=None)
                else:
                    if W < 4:
                        continue
                    u, v = to_local(*pts[1])
                    u2, v2 = to_local(*pts[2])
                    if abs(v) < eps and abs(u2 - u) < eps and abs(v2 - H) < eps and -1.5 <= u / W <= 2.5:
                        return dict(prst="bentConnector3", rect=rect, rot=rot * 60000, flip_h=fh, flip_v=fv, adj=int(round(u / W * 100000)))
    return None


def freeform_line(ctx, name, pts, ln_xml, radius=0.0, closed=False):
    xs, ys = [p[0] for p in pts], [p[1] for p in pts]
    r = dict(x=min(xs), y=min(ys), w=max(xs) - min(xs), h=max(ys) - min(ys))
    loc = [(x - r["x"], y - r["y"]) for x, y in pts]
    P = lambda x, y: f'<a:pt x="{ctx.E(x)}" y="{ctx.E(y)}"/>'  # noqa: E731
    path = f"<a:moveTo>{P(*loc[0])}</a:moveTo>"
    for i in range(1, len(loc)):
        x, y = loc[i]
        if radius and 0 < i < len(loc) - 1:
            (px_, py_), (nx, ny) = loc[i - 1], loc[i + 1]
            d1, d2 = math.hypot(x - px_, y - py_), math.hypot(nx - x, ny - y)
            rr = min(radius, d1 / 2, d2 / 2)
            a = (x - (x - px_) / d1 * rr, y - (y - py_) / d1 * rr)
            b = (x + (nx - x) / d2 * rr, y + (ny - y) / d2 * rr)
            path += f"<a:lnTo>{P(*a)}</a:lnTo><a:quadBezTo>{P(x, y)}{P(*b)}</a:quadBezTo>"
        else:
            path += f"<a:lnTo>{P(x, y)}</a:lnTo>"
    g = (f'<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/><a:pathLst>'
         f'<a:path w="{max(1, ctx.E(r["w"]))}" h="{max(1, ctx.E(r["h"]))}" fill="none">{path}</a:path></a:pathLst></a:custGeom>')
    return sp(ctx, name, r, g, "<a:noFill/>", ln_xml)


def emit_diagram(ctx, tree, op):
    """dg-spec -> a group of shapes. Returns False when the diagram has to be a picture."""
    try:
        spec = json.loads(op["spec"]) if op.get("spec") else None
    except ValueError:
        spec = None
    vb, r = op.get("vb"), op["r"]
    if not spec or not spec.get("native") or not vb or op.get("par", "") not in ("", "xMidYMid meet", "xMidYMid"):
        return False
    s = min(r["w"] / vb[2], r["h"] / vb[3])
    ox, oy = r["x"] + (r["w"] - vb[2] * s) / 2 - vb[0] * s, r["y"] + (r["h"] - vb[3] * s) / 2 - vb[1] * s
    MX, MY = (lambda x: ox + x * s), (lambda y: oy + y * s)
    paper = spec.get("paper") or ctx.paper
    sans = (spec.get("sans") or ctx.sans).split(",")[0].strip().strip("'\"")
    mono = (spec.get("mono") or ctx.mono).split(",")[0].strip().strip("'\"")
    flat = lambda c: blend(c, paper)  # noqa: E731
    gname = ctx.name("Diagram: " + (spec.get("title") or op.get("title") or spec.get("slug", "")))
    grp = parse_xml(f'<p:grpSp {NS}><p:nvGrpSpPr><p:cNvPr id="{ctx.nid()}" name="{esc(gname)}" descr="{esc(spec.get("title", ""))}"/>'
                    f"<p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:grpSp>")
    tree.append(grp)
    items = spec["items"]
    order = {}                                   # item index -> [elements]
    node_ids, node_names = {}, {}

    def R(x, y, w, h):
        return dict(x=MX(x), y=MY(y), w=w * s, h=h * s)

    def run(t, size, color, bold=False, mono_=False, ls=0.0):
        d = dict(s=t, f=mono if mono_ else sans, sz=size * s, w=700 if bold else 400, c=flat(color))
        if ls:
            d["ls"] = ls * s
        return d

    def add(i, el):
        grp.append(el)
        order.setdefault(i, []).append(el)

    # nodes first: connectors need their shape ids
    for i, it in enumerate(items):
        if it["t"] != "node":
            continue
        rr = R(it["x"], it["y"], it["w"], it["h"])
        paras = [dict(runs=[run(n, it["size"], it["name_color"], True)], lh=it["lh"] * s, algn="ctr") for n in it["names"]]
        paras += [dict(runs=[run(n, it["sub_size"], it["sub_color"])], lh=it["sub_lh"] * s, algn="ctr") for n in it["subs"]]
        xml = "".join(para_xml(ctx, p) for p in paras)
        fix = yfix(it["size"] * s, it["lh"] * s, sans)
        ti = 0.29289 * 6 * s
        top = (it["text_top"] - it["y"] - 0.07 * it["size"]) * s + fix - ti      # dg sets the baseline 4 units above the line bottom
        body = body_xml(ctx, xml, "square", (2 * s - ti, top, 2 * s - ti, -ti), "t")
        nm = "Node: " + " ".join(it["names"])
        nid = ctx.nid()
        dash = "dash" if it.get("dash") else None
        add(i, sp(ctx, nm, rr, geom(ctx, rr, 6 * s), ctx.fill(flat(it["fill"])), ctx.ln(it["stroke_w"], flat(it["stroke"]), 1, dash, scale=s), body))
        node_ids[it["id"]], node_names[it["id"]] = nid, " ".join(it["names"])
        ctx.count("diagram node")
        ctx.checks.append(dict(slide=ctx.slide_no, name=nm, lines=len(paras), wrap="square", deco=True, kind="text"))
        if it.get("tag"):
            tg = it["tag"]
            tr_ = R(tg["x"], tg["y"], tg["w"], tg["h"])
            tb = body_xml(ctx, para_xml(ctx, dict(runs=[run(tg["text"], 8, it["stroke"], False, True, 0.6)], lh=10 * s, algn="ctr")), "none",
                          (0, (tg["h"] - 10) / 2 * s + yfix(8 * s, 10 * s, mono) - 0.29289 * 2 * s, 0, 0), "t")
            add(i, sp(ctx, f"Tag: {tg['text']}", tr_, geom(ctx, tr_, 2 * s), "<a:noFill/>", ctx.ln(0.8, flat(it["stroke"]), 0.5, None, scale=s), tb))
            ctx.count("diagram tag")
    for i, it in enumerate(items):
        t = it["t"]
        if t == "node":
            continue
        if t == "zone":
            rr = R(it["x"], it["y"], it["w"], it["h"])
            add(i, sp(ctx, f"Zone: {it['label']}", rr, geom(ctx, rr, 8 * s), ctx.fill(flat(it["fill"])),
                      ctx.ln(it["stroke_w"], flat(it["stroke"]), 1, "dash" if it.get("dashed") else None, scale=s)))
            lr = R(it["lx"], it["ly"], it["lw"], it["lh"])
            tb = body_xml(ctx, para_xml(ctx, dict(runs=[run(it["label"], it["size"], it["color"], True, False, 0.4)], lh=it["lh"] * s, algn="l")),
                          "none", (7 * s - 0.29289 * 2 * s, yfix(it["size"] * s, it["lh"] * s, sans) - 0.29289 * 2 * s, 0, 0), "t")
            add(i, sp(ctx, f"Zone label: {it['label']}", lr, geom(ctx, lr, 2 * s), ctx.fill(paper), "<a:ln><a:noFill/></a:ln>", tb))
            ctx.count("diagram zone")
        elif t == "arrow":
            pts = [(MX(x), MY(y)) for x, y in it["pts"]]
            a, b = it.get("start"), it.get("end")
            nm = f"Connector: {node_names.get(a['node'], '?') if a else '…'} → {node_names.get(b['node'], '?') if b else '…'}"
            lnx = ctx.ln(it["stroke_w"], flat(it["color"]), 1, "dash" if it.get("dashed") else None, head=it.get("head", True), scale=s)
            fit = fit_connector(pts)
            if fit:
                st = (node_ids[a["node"]], a["side"]) if a and a.get("site") else None
                en = (node_ids[b["node"]], b["side"]) if b and b.get("site") else None
                glue = (f'<a:stCxn id="{st[0]}" idx="{st[1]}"/>' if st else "") + (f'<a:endCxn id="{en[0]}" idx="{en[1]}"/>' if en else "")
                av = f'<a:avLst><a:gd name="adj1" fmla="val {fit["adj"]}"/></a:avLst>' if fit["adj"] is not None else "<a:avLst/>"
                add(i, parse_xml(
                    f'<p:cxnSp {NS}><p:nvCxnSpPr><p:cNvPr id="{ctx.nid()}" name="{esc(nm)}"/><p:cNvCxnSpPr>{glue}</p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr>'
                    f'<p:spPr>{xfrm(ctx, fit["rect"], fit["rot"], fit["flip_h"], fit["flip_v"])}<a:prstGeom prst="{fit["prst"]}">{av}</a:prstGeom>{lnx}</p:spPr></p:cxnSp>'))
                ctx.count("connector")
                if st or en:
                    ctx.count("glued connector")
            else:
                add(i, freeform_line(ctx, nm, pts, lnx, radius=8 * s))
                ctx.count("freeform connector")
        elif t == "label":
            rr = R(it["x"], it["y"], it["w"], it["h"])
            llh = it["size"] * 1.3
            tb = body_xml(ctx, para_xml(ctx, dict(runs=[run(it["text"], it["size"], it["color"], False, it.get("mono"), 0.6 if it.get("mono") else 0)],
                                                  lh=llh * s, algn="ctr")), "none",
                          (0, (it["h"] - llh) / 2 * s + yfix(it["size"] * s, llh * s, mono if it.get("mono") else sans) - 0.29289 * 2 * s, 0, 0), "t")
            add(i, sp(ctx, f"Label: {it['text']}", rr, geom(ctx, rr, 2 * s), ctx.fill(paper), "<a:ln><a:noFill/></a:ln>", tb))
            ctx.count("diagram label")
        elif t == "text":
            add(i, _dg_text(ctx, it, MX, MY, s, run, paper))
            ctx.count("diagram text")
        elif t == "rect":
            rr = R(it["x"], it["y"], it["w"], it["h"])
            f_, st_ = parse_color(it["fill"]), parse_color(it["stroke"])
            add(i, sp(ctx, ctx.name("Shape"), rr, geom(ctx, rr, it.get("rx", 0) * s), ctx.fill(*f_) if f_ else "<a:noFill/>",
                      ctx.ln(it["stroke_w"], st_[0], st_[1], "dash" if it.get("dash") else None, scale=s) if st_ else "<a:ln><a:noFill/></a:ln>"))
            ctx.count("diagram shape")
        elif t == "circle":
            rr = R(it["cx"] - it["r"], it["cy"] - it["r"], 2 * it["r"], 2 * it["r"])
            f_, st_ = parse_color(it["fill"]), parse_color(it["stroke"])
            add(i, sp(ctx, ctx.name("Dot"), rr, '<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>', ctx.fill(*f_) if f_ else "<a:noFill/>",
                      ctx.ln(it["stroke_w"], st_[0], st_[1], None, scale=s) if st_ else "<a:ln><a:noFill/></a:ln>"))
            ctx.count("diagram shape")
        elif t == "line":
            st_ = parse_color(it["stroke"])
            if not st_:
                continue
            pts = [(MX(x), MY(y)) for x, y in it["pts"]]
            lnx = ctx.ln(it["stroke_w"], st_[0], st_[1] * it.get("opacity", 1), "dash" if it.get("dash") else None, scale=s)
            if len(pts) == 2:
                add(i, line_shape(ctx, ctx.name("Line"), pts[0][0], pts[0][1], pts[1][0], pts[1][1], lnx))
            else:
                add(i, freeform_line(ctx, ctx.name("Line"), pts, lnx))
            ctx.count("diagram line")
        elif t == "chart":
            for el in _dg_chart(ctx, it, R, s, flat, sans, run, MX, MY, paper):
                add(i, el)
    # z-order as drawn in the SVG
    for i in sorted(order):
        for el in order[i]:
            grp.append(el)
    # group frame = union of the children
    x0 = y0 = 10 ** 12
    x1 = y1 = -10 ** 12
    for off in grp.xpath("./*/p:spPr/a:xfrm | ./p:graphicFrame/p:xfrm"):
        o, e = off.find("{*}off"), off.find("{*}ext")
        cx_, cy_ = int(e.get("cx")), int(e.get("cy"))
        if off.get("rot") in ("5400000", "16200000"):
            mx, my = int(o.get("x")) + cx_ / 2, int(o.get("y")) + cy_ / 2
            ax, ay, bx_, by_ = mx - cy_ / 2, my - cx_ / 2, mx + cy_ / 2, my + cx_ / 2
        else:
            ax, ay, bx_, by_ = int(o.get("x")), int(o.get("y")), int(o.get("x")) + cx_, int(o.get("y")) + cy_
        x0, y0, x1, y1 = min(x0, ax), min(y0, ay), max(x1, bx_), max(y1, by_)
    if x1 < x0:
        tree.remove(grp)
        return True
    x0, y0, x1, y1 = int(x0), int(y0), int(math.ceil(x1)), int(math.ceil(y1))
    grp.grpSpPr.append(parse_xml(f'<a:xfrm {NS}><a:off x="{x0}" y="{y0}"/><a:ext cx="{x1 - x0}" cy="{y1 - y0}"/>'
                                 f'<a:chOff x="{x0}" y="{y0}"/><a:chExt cx="{x1 - x0}" cy="{y1 - y0}"/></a:xfrm>'))
    ctx.count("diagram group")
    return True


def _text_w(t, size, mono=False):
    marks = sum(1 for ch in t if ch in "ัิีึืฺุู็่้๊๋์ํ")
    return (len(t) - marks) * size * (0.6 if mono else 0.56)


def _dg_text(ctx, it, MX, MY, s, run, paper):
    size = it["size"]
    w = _text_w(it["text"], size, it.get("mono")) + (8 if it.get("mask") else 0)
    anchor = it.get("anchor", "start")
    pad = 4 if it.get("mask") else 0
    x0 = it["x"] - pad if anchor == "start" else (it["x"] - w / 2 if anchor == "middle" else it["x"] - w + pad)
    rr = dict(x=MX(x0), y=MY(it["y"] - 1.068 * size), w=w * s, h=1.3 * size * s)
    algn = {"start": "l", "middle": "ctr", "end": "r"}[anchor]
    ins = (pad * s if algn == "l" else 0, 0, pad * s if algn == "r" else 0, 0)
    rr["y"] += yfix(size * s, 1.3 * size * s, ctx.mono if it.get("mono") else ctx.sans)
    tb = body_xml(ctx, para_xml(ctx, dict(runs=[run(it["text"], size, it["color"], it.get("bold"), it.get("mono"))], lh=1.3 * size * s, algn=algn)),
                  "none", ins, "t")
    return sp(ctx, ctx.name("Text: " + it["text"][:40]), rr, geom(ctx, rr, 2 * s if it.get("mask") else 0),
              ctx.fill(paper) if it.get("mask") else "<a:noFill/>", "<a:ln><a:noFill/></a:ln>", tb, txbox=True)


def _dg_chart(ctx, it, R, s, flat, sans, run, MX, MY, paper):
    """A native PowerPoint chart (Edit Data works) styled like the SVG that dg.chart() drew."""
    from pptx.chart.data import CategoryChartData
    from pptx.dml.color import RGBColor
    from pptx.enum.chart import (XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION, XL_MARKER_STYLE,
                                 XL_TICK_LABEL_POSITION, XL_TICK_MARK)
    from pptx.util import Pt

    kind, stacked = it["kind"], it.get("stacked")
    rgb = lambda c: RGBColor.from_string(flat(c)[1:])  # noqa: E731
    pt = lambda units: Pt(max(1, round(units * s * ctx.f, 1)))  # noqa: E731
    dec = it.get("decimals", 0)
    numfmt = "#,##0" + ("." + "0" * dec if dec else "") + (f'"{it["unit"]}"' if it.get("unit") else "")
    cd = CategoryChartData(number_format=numfmt)
    cd.categories = it["categories"]
    for k, ser in enumerate(it["series"]):
        cd.add_series(ser["name"] or f"Series {k + 1}", ser["values"])
    ctype = {("column", False): XL_CHART_TYPE.COLUMN_CLUSTERED, ("column", True): XL_CHART_TYPE.COLUMN_STACKED,
             ("bar", False): XL_CHART_TYPE.BAR_CLUSTERED, ("bar", True): XL_CHART_TYPE.BAR_STACKED,
             ("line", False): XL_CHART_TYPE.LINE_MARKERS, ("pie", False): XL_CHART_TYPE.PIE,
             ("doughnut", False): XL_CHART_TYPE.DOUGHNUT}[(kind, bool(stacked) and kind in ("column", "bar"))]
    rr = R(it["x"], it["y"], it["w"], it["h"])
    gf = ctx.slide.shapes.add_chart(ctype, Emu(ctx.X(rr["x"])), Emu(ctx.Y(rr["y"])), Emu(ctx.E(rr["w"])), Emu(ctx.E(rr["h"])), cd)
    gf.name = ctx.name("Chart")
    chart = gf.chart
    chart.has_title = False
    chart.font.name = sans
    chart.font.size = pt(10.5)
    chart.font.color.rgb = rgb(it["ink"])
    multi = len(it["series"]) > 1
    plot = chart.plots[0]
    labels = it.get("labels", True)
    accent = flat(it.get("accent") or it["series"][0]["color"])
    if kind in ("pie", "doughnut"):
        chart.has_legend = False
        ser = plot.series[0]
        for i, c in enumerate(it["point_colors"]):
            p = ser.points[i]
            p.format.fill.solid(); p.format.fill.fore_color.rgb = rgb(c)
            p.format.line.color.rgb = rgb(paper); p.format.line.width = pt(1.5)
        plot.has_data_labels = False
        if kind == "doughnut":
            dn = chart._chartSpace.xpath(".//c:doughnutChart")[0]
            for hs in dn.xpath("./c:holeSize"):
                dn.remove(hs)
            dn.append(parse_xml(f'<c:holeSize xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" val="{int(round(it.get("hole", 0.58) * 100))}"/>'))
    else:
        va, ca = chart.value_axis, chart.category_axis
        va.minimum_scale, va.maximum_scale, va.major_unit = 0, it["vmax"], it["step"]
        va.has_major_gridlines = True
        va.major_gridlines.format.line.color.rgb = rgb(it["grid"]); va.major_gridlines.format.line.width = pt(0.8)
        va.format.line.fill.background()
        va.major_tick_mark = XL_TICK_MARK.NONE; va.minor_tick_mark = XL_TICK_MARK.NONE
        va.tick_labels.font.size = pt(9.5); va.tick_labels.font.color.rgb = rgb(it["muted"])
        va.tick_labels.number_format = numfmt; va.tick_labels.number_format_is_linked = False
        ca.format.line.color.rgb = rgb(it["axis"]); ca.format.line.width = pt(1)
        ca.major_tick_mark = XL_TICK_MARK.NONE; ca.minor_tick_mark = XL_TICK_MARK.NONE
        ca.tick_labels.font.size = pt(10.5); ca.tick_labels.font.color.rgb = rgb(it["ink"])
        ca.has_major_gridlines = False
        if kind == "bar":                     # first category on top, value labels still at the bottom
            ca.reverse_order = True
            va.tick_label_position = XL_TICK_LABEL_POSITION.HIGH
        chart.has_legend = multi
        if multi:
            chart.legend.position = XL_LEGEND_POSITION.BOTTOM
            chart.legend.include_in_layout = False
            chart.legend.font.size = pt(10.5); chart.legend.font.color.rgb = rgb(it["ink"])
        if kind in ("column", "bar"):
            nser = len(it["series"])
            plot.gap_width = int(round(0.38 / 0.62 * (1 if stacked else nser) * 100))
            plot.overlap = 100 if stacked else 0
            for k, (ser, sd) in enumerate(zip(plot.series, it["series"])):
                ser.format.fill.solid(); ser.format.fill.fore_color.rgb = rgb(sd["color"])
                ser.invert_if_negative = False
                if it.get("point_colors"):
                    for i, c in enumerate(it["point_colors"]):
                        p = ser.points[i]
                        p.format.fill.solid(); p.format.fill.fore_color.rgb = rgb(c)
            if labels and not stacked:
                for ser, sd in zip(plot.series, it["series"]):
                    cols = it.get("point_colors") or [sd["color"]] * len(it["categories"])
                    whole = all(flat(c) == accent for c in cols)          # the accent series: every label in accent
                    dl = ser.data_labels
                    dl.show_value = True
                    dl.number_format, dl.number_format_is_linked = numfmt, False
                    dl.position = XL_LABEL_POSITION.OUTSIDE_END
                    dl.font.size = pt(10); dl.font.bold = whole
                    dl.font.color.rgb = rgb(it["accent"] if whole else it["muted"])
                    if not whole:
                        for i, c in enumerate(cols):
                            if flat(c) == accent:
                                f_ = ser.points[i].data_label.font
                                f_.size = pt(10); f_.bold = True; f_.color.rgb = rgb(c)
                                ser.points[i].data_label.position = XL_LABEL_POSITION.OUTSIDE_END
        else:
            for k, (ser, sd) in enumerate(zip(plot.series, it["series"])):
                is_f = k == (it.get("focal_index") or 0)
                ser.smooth = False
                ser.format.line.color.rgb = rgb(sd["color"]); ser.format.line.width = pt(2 if is_f else 1.4)
                if is_f:
                    ser.marker.style = XL_MARKER_STYLE.CIRCLE; ser.marker.size = max(2, min(72, int(round(7 * s * ctx.f))))
                    ser.marker.format.fill.solid(); ser.marker.format.fill.fore_color.rgb = rgb(sd["color"])
                    ser.marker.format.line.color.rgb = rgb(sd["color"])
                    if labels:
                        dl = ser.data_labels
                        dl.show_value = True
                        dl.number_format, dl.number_format_is_linked = numfmt, False
                        dl.position = XL_LABEL_POSITION.ABOVE
                        dl.font.size = pt(10); dl.font.bold = True; dl.font.color.rgb = rgb(sd["color"])
                else:
                    ser.marker.style = XL_MARKER_STYLE.NONE
    _chart_xml(chart, it)
    out = [gf._element]
    for ov in it.get("overlay", []):
        if ov["t"] == "rect":
            orr = R(ov["x"], ov["y"], ov["w"], ov["h"])
            el = sp(ctx, ctx.name("Legend key"), orr, geom(ctx, orr, ov.get("rx", 0) * s), ctx.fill(flat(ov["fill"])), "<a:ln><a:noFill/></a:ln>")
        else:
            el = _dg_text(ctx, ov, MX, MY, s, run, paper)
        ctx.slide.shapes._spTree.append(el)
        out.append(el)
    ctx.count("native chart")
    return out


def _chart_xml(chart, it):
    """What python-pptx has no API for: no chart-area fill, plot area and legend at the SVG's place, ea/cs fonts."""
    C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
    A = "http://schemas.openxmlformats.org/drawingml/2006/main"
    cs = chart._chartSpace
    c = lambda xml: parse_xml(xml.replace(">", f' xmlns:c="{C}" xmlns:a="{A}">', 1))  # noqa: E731
    for old in cs.xpath("./c:spPr"):
        cs.remove(old)
    sppr = c("<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>")
    anchor = cs.xpath("./c:txPr | ./c:externalData | ./c:printSettings | ./c:userShapes | ./c:extLst")
    if anchor:
        anchor[0].addprevious(sppr)
    else:
        cs.append(sppr)
    for rc_ in cs.xpath("./c:roundedCorners"):
        cs.remove(rc_)

    def manual(box, target=True):
        x, y, w, h = box
        fx, fy, fw, fh = (x - it["x"]) / it["w"], (y - it["y"]) / it["h"], w / it["w"], h / it["h"]
        return c("<c:layout><c:manualLayout>" + ('<c:layoutTarget val="inner"/>' if target else "")
                 + f'<c:xMode val="edge"/><c:yMode val="edge"/><c:x val="{fx:.4f}"/><c:y val="{fy:.4f}"/>'
                 f'<c:w val="{fw:.4f}"/><c:h val="{fh:.4f}"/></c:manualLayout></c:layout>')

    pa = cs.xpath("./c:chart/c:plotArea")[0]
    for lay in pa.xpath("./c:layout"):
        pa.remove(lay)
    pa.insert(0, manual(it["plot"]))
    for old in pa.xpath("./c:spPr"):
        pa.remove(old)
    pa.append(c("<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>"))
    lg = cs.xpath("./c:chart/c:legend")
    if lg and it.get("legend"):
        for lay in lg[0].xpath("./c:layout"):
            lg[0].remove(lay)
        pos = lg[0].xpath("./c:legendPos")
        if pos:
            pos[0].addnext(manual(it["legend"], False))
        else:
            lg[0].insert(0, manual(it["legend"], False))
    for latin in cs.xpath(".//a:latin"):
        parent = latin.getparent()
        face = latin.get("typeface")
        if parent.find(f"{{{A}}}cs") is None:
            ea = parse_xml(f'<a:ea xmlns:a="{A}" typeface="{esc(face)}"/>')
            cs_ = parse_xml(f'<a:cs xmlns:a="{A}" typeface="{esc(face)}"/>')
            latin.addnext(ea); ea.addnext(cs_)


def emit_picture_for(ctx, tree, op, name):
    """Fallback for one element: its box cropped out of a 2x render of the slide."""
    if not ctx.crop:
        return
    path = ctx.crop(ctx.slide_no, op["r"])
    if path:
        pic(ctx, ctx.slide.part, tree, ctx.name(name), path, op["r"], op.get("title", ""))
        ctx.count("diagram picture" if name.startswith("Diagram") else "picture")


def merge_single_text(ops):
    """A decorated box whose only loose text is one undecorated text block takes that text into
    its own text frame (card, takeaway strip), so the box and its words move together."""
    drop = set()
    for i, op in enumerate(ops):
        d = op.get("deco")
        if op["t"] != "box" or not d or op.get("text") or op.get("root") or op.get("pseudo") or d.get("clip"):
            continue
        if not (d.get("bg") or all(d.get("sides") or [None])):
            continue
        kids = [j for j, o in enumerate(ops) if o.get("par_") == i]
        texts = [j for j in kids if ops[j]["t"] == "box" and not ops[j].get("deco") and ops[j].get("text") and not ops[j].get("title")]
        if len(texts) != 1 or any(ops[j]["t"] in ("svg", "table") for j in kids):
            continue
        child = ops[texts[0]]
        t = copy.deepcopy(child["text"])
        t.pop("loose", None)
        # the text may use the box up to its right padding (taken as equal to the left one),
        # or up to the next thing to its right
        cb, r = t["cb"], op["r"]
        left_pad = max(0.0, min(ops[j]["r"]["x"] for j in kids) - r["x"])
        right = r["x"] + r["w"] - left_pad
        for j in kids:
            o = ops[j]["r"]
            if j != texts[0] and o["x"] >= cb["x"] + cb["w"] - 1 and o["y"] < cb["y"] + cb["h"] and o["y"] + o["h"] > cb["y"]:
                right = min(right, o["x"] - 8)
        if right > cb["x"] + cb["w"]:
            cb["w"] = right - cb["x"]
            for p in t["paras"]:
                p["r"] = right
        op["text"] = t
        drop.add(texts[0])
    return [o for j, o in enumerate(ops) if j not in drop]


def emit_slide(ctx, slide, data, layout=None):
    """All measured items of one slide -> shapes on `slide`. `layout` receives footer logos."""
    ctx.slide, ctx.names = slide, {}
    ctx.slide_no = data["n"]
    tree = slide.shapes._spTree
    ops = merge_single_text(data["ops"])
    title = next((o for o in ops if o.get("title") and o.get("text")), None)
    emit_title(ctx, slide, title, data.get("dataTitle"))
    ltree = layout.shapes._spTree if layout is not None else None
    lpart = layout.part if layout is not None else None
    for op in ops:
        if op is title:
            continue
        t = op["t"]
        if t == "box":
            if ".pg" in op.get("hint", "") and op.get("text"):
                op["text"]["field"] = 1
            emit_box(ctx, tree, op, ltree, lpart)
        elif t == "table":
            emit_table(ctx, tree, op)
        elif t == "svg":
            if not emit_diagram(ctx, tree, op):
                emit_picture_for(ctx, tree, op, "Diagram: " + (op.get("title") or "picture"))
        elif t == "img":
            path = url_path(op.get("src"))
            if path and path.suffix.lower() != ".svg":
                pic(ctx, slide.part, tree, ctx.name("Picture"), path, op["r"]); ctx.count("picture")
            else:
                emit_picture_for(ctx, tree, op, "Picture")
