"""Diagram primitives for slide-studio decks: inline SVG skinned from the deck's theme.

Copied into every new deck as <deck>/diagrams/dg.py, next to diagrams.py (the deck's own
diagram definitions). Grammar follows the diagram-design rules bundled with the skill
(references/diagram/): orthogonal connectors with r=8 corners, arrows drawn before nodes,
labels masked with a paper-coloured box sitting 8px off the line, at most two accent
elements per diagram, about 9 nodes, deletion before addition.

    from dg import C, D, H, V, hv, vh, vhv, inject, load_theme   # colours: C.ink, C.accent ...
    load_theme("../assets/theme.json")          # sets the palette below
    d = D("sys", 1032, 300, "title for screen readers", "longer description")
    d.arrow(H(200, 150, 252)); d.node(0, 112, 200, 76, "Branch", "sub line")
    svg = d.render()

Then put <!--DIAG:sys--><!--/DIAG:sys--> in the deck (inside a .dgwrap) and inject().

Every primitive also records what it drew. render() writes that record into the SVG as
<metadata class="dg-spec"> (JSON), and build_pptx.py turns it into PowerPoint shapes: nodes with
their text inside, connectors glued to the nodes, masked labels, native charts. Hand-written SVG
appended to d.extra is recorded only when it is a plain <rect>, <circle>, <line>, <text> or a
straight / right-angled <path>; anything else makes that diagram a picture in the PPTX, and so
does D(..., native=False).
"""
import json
import math
import re
from pathlib import Path
from types import SimpleNamespace

PAPER, INK, MUTED, SOFT = "#FDFDFB", "#214139", "#4F5B57", "#8A9792"
ACCENT, ACCENT_TINT, LINK, LINK_TINT = "#B18E50", "#F7F1E5", "#357A63", "#E3EFE9"
SANS = "Sarabun, Tahoma, 'Leelawadee UI', sans-serif"
MONO = "Consolas, monospace"
KINDS, STROKES = {}, {}
# Live palette. `from dg import INK` copies the value at import time (before load_theme runs),
# so in diagrams.py read colours as C.ink, C.accent ... (or dg.INK): those follow the theme.
C = SimpleNamespace()


def _rgba(hex_, a):
    h = hex_.lstrip("#")
    return f"rgba({int(h[0:2],16)},{int(h[2:4],16)},{int(h[4:6],16)},{a})"


def _rebuild():
    C.__dict__.update(paper=PAPER, ink=INK, muted=MUTED, soft=SOFT, accent=ACCENT, accent_tint=ACCENT_TINT,
                      link=LINK, link_tint=LINK_TINT, sans=SANS, mono=MONO)
    KINDS.clear(); STROKES.clear()
    KINDS.update({
        "backend":  ("#FFFFFF", INK, None),             # default box
        "focal":    (ACCENT_TINT, ACCENT, None),        # the one thing the slide is about (max 2)
        "store":    (_rgba(INK, .05), MUTED, None),     # database / file / table
        "external": (_rgba(INK, .03), _rgba(INK, .35), None),  # outside our control
        "input":    (_rgba(MUTED, .10), SOFT, None),    # source / trigger
        "link":     (LINK_TINT, LINK, None),            # integration / interface
        "dark":     (INK, INK, None),                   # end result, dashboard
        "optional": (_rgba(INK, .02), _rgba(INK, .30), "4,3"),  # future / not built / manual
    })
    STROKES.update({"muted": MUTED, "accent": ACCENT, "link": LINK})


def load_theme(path):
    """Map the deck theme onto the diagram roles (paper, ink, muted, soft, accent, link)."""
    global PAPER, INK, MUTED, SOFT, ACCENT, ACCENT_TINT, LINK, LINK_TINT, SANS, MONO
    t = json.loads(Path(path).read_text(encoding="utf-8"))
    c = t["colors"]
    PAPER, INK, MUTED, SOFT = c["paper"], c["brand"], c["muted"], c["soft"]
    ACCENT, ACCENT_TINT, LINK, LINK_TINT = c["hl"], c["hl_tint"], c["accent"], c["tint"]
    SANS, MONO = t["fonts"]["sans"], t["fonts"]["mono"]
    _rebuild()


_rebuild()


def esc(t):
    return t.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def text_w(t, size, mono=False):
    """Rough text width. Thai combining marks take no width; Latin/Thai glyph ~0.56em."""
    marks = sum(1 for ch in t if ch in "ัิีึืฺุู็่้๊๋์ํ")
    return (len(t) - marks) * size * (0.6 if mono else 0.56)


class _S(str):
    """SVG text that also carries what it drew (a list of spec items for the PPTX builder)."""
    spec = ()


def _rec(svg, *items):
    s = _S(svg)
    s.spec = list(items)
    return s


_NUM = r"-?\d+(?:\.\d+)?(?:e-?\d+)?"


def path_points(d):
    """Corner points of a path made of M, H, V, L and Q (the r=8 corners of the helpers below).
    None when the path uses anything else (curves, arcs, relative commands)."""
    pts, cur = [], None
    for cmd, args in re.findall(r"([A-Za-z])([^A-Za-z]*)", d):
        n = [float(v) for v in re.findall(_NUM, args)]
        try:
            if cmd == "M":
                if cur is not None:
                    return None
                cur = (n[0], n[1])
            elif cmd == "H":
                cur = (n[0], cur[1])
            elif cmd == "V":
                cur = (cur[0], n[0])
            elif cmd == "L":
                cur = (n[0], n[1])
            elif cmd == "Q":
                pts.append((n[0], n[1]))
                cur = (n[2], n[3])
            else:
                return None
        except (IndexError, TypeError):
            return None
        pts.append(cur)
    out = []
    for p in pts:                                   # drop repeats and points on a straight run
        if out and abs(p[0] - out[-1][0]) < 1e-6 and abs(p[1] - out[-1][1]) < 1e-6:
            continue
        if len(out) >= 2:
            (ax, ay), (bx, by) = out[-2], out[-1]
            if abs((bx - ax) * (p[1] - ay) - (by - ay) * (p[0] - ax)) < 1e-6:
                out[-1] = p
                continue
        out.append(p)
    return [[round(x, 2), round(y, 2)] for x, y in out] if len(out) >= 2 else None


def _attrs(tag):
    return dict(re.findall(r'([\w:-]+)="([^"]*)"', tag))


def _parse_simple(svg):
    """Spec items for hand-written SVG made only of plain rect / circle / line / text / straight
    path elements. None = something else is in there (the diagram then becomes a picture)."""
    items, pos = [], 0
    pat = re.compile(r"<(rect|circle|line|path)\b([^<>]*?)/>|<(text)\b([^<>]*)>([^<]*)</text>", re.S)
    for m in pat.finditer(svg):
        if svg[pos:m.start()].strip():
            return None
        pos = m.end()
        tag = m.group(1) or m.group(3)
        a = _attrs(m.group(2) or m.group(4))
        if any(k in a for k in ("transform", "filter", "mask", "clip-path", "marker-end", "marker-start", "style", "class")):
            return None
        if any("url(" in v for v in a.values()):
            return None
        try:
            f = lambda k, dflt=0.0: float(a.get(k, dflt))  # noqa: E731
            common = dict(fill=a.get("fill", "#000000"), stroke=a.get("stroke", "none"),
                          stroke_w=f("stroke-width", 1), dash=a.get("stroke-dasharray") or None,
                          opacity=f("opacity", 1) * 1.0)
            if tag == "rect":
                items.append(dict(t="rect", x=f("x"), y=f("y"), w=f("width"), h=f("height"), rx=f("rx"), **common))
            elif tag == "circle":
                items.append(dict(t="circle", cx=f("cx"), cy=f("cy"), r=f("r"), **common))
            elif tag == "line":
                items.append(dict(t="line", pts=[[f("x1"), f("y1")], [f("x2"), f("y2")]], **common))
            elif tag == "path":
                pts = path_points(a.get("d", ""))
                if not pts or a.get("fill", "none") != "none" and len(pts) > 2:
                    return None
                items.append(dict(t="line", pts=pts, **common))
            else:
                items.append(dict(t="text", x=f("x"), y=f("y"), text=_unesc(m.group(5)), size=f("font-size", 11),
                                  color=a.get("fill", INK), bold=a.get("font-weight") in ("bold", "600", "700"),
                                  anchor=a.get("text-anchor", "start"), mask=False,
                                  mono="mono" in a.get("font-family", "").lower() or "consolas" in a.get("font-family", "").lower()))
        except ValueError:
            return None
    if svg[pos:].strip():
        return None
    return items


def _unesc(t):
    return t.replace("&lt;", "<").replace("&gt;", ">").replace("&amp;", "&")


def _nice(v):
    """A round axis maximum and step for values up to v (4 to 6 steps)."""
    if v <= 0:
        return 1.0, 0.25
    raw = v / 5
    mag = 10 ** math.floor(math.log10(raw))
    step = next(s * mag for s in (1, 2, 2.5, 5, 10) if s * mag >= raw - 1e-12)
    top = math.ceil(v / step - 1e-9) * step
    return top, step


class D:
    def __init__(self, slug, w, h, title, desc, native=True):
        """native=False: this diagram goes into the PPTX as a picture instead of shapes."""
        self.slug, self.w, self.h = slug, w, h
        self.title, self.desc, self.native = title, desc, native
        self.zones, self.arrows, self.labels, self.nodes, self.extra = [], [], [], [], []

    def zone(self, x, y, w, h, label, dashed=False):
        """A boundary (team, system, network) with its label notched into the top edge."""
        dash = ' stroke-dasharray="5,4"' if dashed else ""
        lw = text_w(label, 10) + 14
        self.zones.append(_rec(
            f'<rect x="{x}" y="{y}" width="{w}" height="{h}" rx="8" fill="{_rgba(INK, .025)}" '
            f'stroke="{_rgba(INK, .18)}" stroke-width="0.9"{dash}/>'
            f'<rect x="{x+12}" y="{y-7}" width="{lw:.0f}" height="14" rx="2" fill="{PAPER}"/>'
            f'<text x="{x+19}" y="{y+3.5}" fill="{MUTED}" font-size="10" font-weight="bold" '
            f'font-family="{SANS}" letter-spacing="0.4">{esc(label)}</text>',
            dict(t="zone", x=x, y=y, w=w, h=h, label=label, dashed=dashed, fill=_rgba(INK, .025),
                 stroke=_rgba(INK, .18), stroke_w=0.9, lx=x + 12, ly=y - 7, lw=round(lw), lh=14,
                 color=MUTED, size=10)))

    def node(self, x, y, w, h, name, sub=None, kind="backend", tag=None, size=13):
        """name / sub may be a list for several lines; tag is a small mono label (API, DB)."""
        fill, stroke, dash = KINDS[kind]
        dash_attr = f' stroke-dasharray="{dash}"' if dash else ""
        name_c = "#FFFFFF" if kind == "dark" else INK
        sub_c = _rgba("#FFFFFF", .85) if kind == "dark" else MUTED
        sw = 1.4 if kind == "focal" else 1
        out = [f'<rect x="{x}" y="{y}" width="{w}" height="{h}" rx="6" fill="{PAPER}"/>',
               f'<rect x="{x}" y="{y}" width="{w}" height="{h}" rx="6" fill="{fill}" '
               f'stroke="{stroke}" stroke-width="{sw}"{dash_attr}/>']
        tag_spec = None
        if tag:
            tw = text_w(tag, 8, mono=True) + 10
            out.append(f'<rect x="{x+8}" y="{y+7}" width="{tw:.0f}" height="13" rx="2" fill="none" '
                       f'stroke="{stroke}" stroke-opacity="0.5" stroke-width="0.8"/>'
                       f'<text x="{x+8+tw/2:.1f}" y="{y+16.5}" fill="{stroke}" font-size="8" '
                       f'font-family="{MONO}" text-anchor="middle" letter-spacing="0.6">{esc(tag)}</text>')
            tag_spec = dict(text=tag, x=x + 8, y=y + 7, w=round(tw), h=13)
        names = name if isinstance(name, list) else [name]
        subs = [] if sub is None else (sub if isinstance(sub, list) else [sub])
        lh, slh = size + 4, 14
        block = len(names) * lh + len(subs) * slh
        top = y + (h - block) / 2 + (6 if tag else 0)
        cx = x + w / 2
        for i, n in enumerate(names):
            out.append(f'<text x="{cx}" y="{top + lh*(i+1) - 4:.1f}" fill="{name_c}" font-size="{size}" '
                       f'font-weight="bold" font-family="{SANS}" text-anchor="middle">{esc(n)}</text>')
        for i, sb in enumerate(subs):
            out.append(f'<text x="{cx}" y="{top + len(names)*lh + slh*(i+1) - 3:.1f}" fill="{sub_c}" '
                       f'font-size="10.5" font-family="{SANS}" text-anchor="middle">{esc(sb)}</text>')
        self.nodes.append(_rec("".join(out), dict(
            t="node", x=x, y=y, w=w, h=h, names=names, subs=subs, kind=kind, tag=tag_spec, size=size,
            fill=fill, stroke=stroke, stroke_w=sw, dash=dash, name_color=name_c, sub_color=sub_c,
            lh=lh, sub_lh=slh, sub_size=10.5, text_top=round(top, 2))))

    def arrow(self, d, kind="muted", dashed=False, head=True):
        """d is an SVG path from the helpers below. kind: muted (default), link, accent (max 2)."""
        dash = ' stroke-dasharray="5,4"' if dashed else ""
        mk = f' marker-end="url(#{self.slug}-ar-{kind})"' if head else ""
        sw = 1.6 if kind == "accent" else 1.25
        pts = path_points(str(d))
        spec = (dict(t="arrow", pts=pts, kind=kind, color=STROKES[kind], stroke_w=sw, dashed=dashed, head=head)
                if pts else dict(t="raw"))
        self.arrows.append(_rec(f'<path d="{d}" fill="none" stroke="{STROKES[kind]}" '
                                f'stroke-width="{sw}"{dash}{mk}/>', spec))

    def label(self, x, y, t, side="above", mono=False, color=None):
        """(x, y) is a point on the connector; the masked label sits 8px off it."""
        size = 9 if mono else 10
        w, h = text_w(t, size, mono) + 12, 15
        if side == "above":
            rx, ry = x - w / 2, y - 8 - h
        elif side == "below":
            rx, ry = x - w / 2, y + 8
        elif side == "right":
            rx, ry = x + 8, y - h / 2
        else:
            rx, ry = x - 8 - w, y - h / 2
        fam = MONO if mono else SANS
        ls = ' letter-spacing="0.6"' if mono else ""
        self.labels.append(_rec(
            f'<rect x="{rx:.1f}" y="{ry:.1f}" width="{w:.1f}" height="{h}" rx="2" fill="{PAPER}"/>'
            f'<text x="{rx + w/2:.1f}" y="{ry + 11:.1f}" fill="{color or MUTED}" font-size="{size}" '
            f'font-family="{fam}" text-anchor="middle"{ls}>{esc(t)}</text>',
            dict(t="label", x=round(rx, 1), y=round(ry, 1), w=round(w, 1), h=h, text=t, mono=mono,
                 color=color or MUTED, size=size)))

    def text(self, x, y, t, size=11, color=None, bold=False, anchor="start", mask=False):
        """Free text (column headings, legends, axis labels). mask=True puts a paper-coloured box
        behind it so it stays readable where it crosses grid or connector lines."""
        fw = ' font-weight="bold"' if bold else ""
        svg = ""
        if mask:
            w = text_w(t, size) + 8
            x0 = x - 4 if anchor == "start" else (x - w / 2 if anchor == "middle" else x - w + 4)
            svg = f'<rect x="{x0:.1f}" y="{y - size:.1f}" width="{w:.1f}" height="{size + 5}" rx="2" fill="{PAPER}"/>'
        svg += (f'<text x="{x}" y="{y}" fill="{color or INK}" font-size="{size}"{fw} '
                f'font-family="{SANS}" text-anchor="{anchor}">{esc(t)}</text>')
        self.extra.append(_rec(svg, dict(t="text", x=x, y=y, text=t, size=size, color=color or INK, bold=bold,
                                         anchor=anchor, mask=mask, mono=False)))

    # ---- charts: SVG for the deck, data for a native PowerPoint chart ----
    def chart(self, kind, categories, series, x=0, y=0, w=None, h=None, stacked=False, focal=None,
              decimals=0, unit="", labels=True):
        """A data chart. kind: "column", "bar" (horizontal), "line", "pie", "doughnut".

        categories   labels on the category axis (or the slices)
        series       [("name", [v, v, ...]), ...]; a plain list of numbers = one unnamed series
        x, y, w, h   box inside the diagram (default: the whole canvas)
        stacked      column / bar only: stack the series
        focal        what carries the accent colour: a category (one series, pie) or a series name
                     (several series). Default: the first series, or no bar at all.
        decimals     digits after the point on values; unit is added to the value labels
        labels       False hides the value labels

        The value axis always starts at 0. Keep to 2 accents: the focal item and at most one more.
        In the PPTX this becomes a real chart (right-click > Edit Data works).
        """
        if kind not in ("column", "bar", "line", "pie", "doughnut"):
            raise ValueError(f"chart kind {kind!r}: use column, bar, line, pie or doughnut")
        w, h = (self.w - x if w is None else w), (self.h - y if h is None else h)
        if series and not isinstance(series[0], (list, tuple)):
            series = [("", list(series))]
        series = [(str(n), [float(v) for v in vals]) for n, vals in series]
        cats = [str(c) for c in categories]
        nser, ncat = len(series), len(cats)
        multi = nser > 1
        fmt = lambda v: f"{v:,.{decimals}f}{unit}"  # noqa: E731
        o, overlay = [], []
        # colours: series colours when there are several series, point colours otherwise
        base = [ACCENT, LINK, MUTED, SOFT, _rgba(INK, .30), _rgba(MUTED, .45)]
        if multi:
            names = [n for n, _ in series]
            fi = names.index(focal) if focal in names else (focal if isinstance(focal, int) else 0)
            rest = iter(base[1:])
            ser_col = [base[0] if i == fi else next(rest, SOFT) for i in range(nser)]
            pt_col = None
        else:
            fi = cats.index(focal) if focal in cats else (focal if isinstance(focal, int) else None)
            ser_col = [ACCENT if kind == "line" else MUTED]
            if kind in ("pie", "doughnut"):
                greys = iter([MUTED, SOFT, _rgba(INK, .30), _rgba(MUTED, .45), _rgba(INK, .15), _rgba(MUTED, .25)] * 3)
                pt_col = [ACCENT if i == fi else next(greys) for i in range(ncat)]
            elif kind == "line":
                pt_col = None
            else:
                pt_col = [ACCENT if i == fi else MUTED for i in range(ncat)]
        spec = dict(t="chart", kind=kind, x=x, y=y, w=w, h=h, categories=cats,
                    series=[dict(name=n, values=v, color=c) for (n, v), c in zip(series, ser_col)],
                    point_colors=pt_col, stacked=bool(stacked), decimals=decimals, unit=unit, labels=bool(labels),
                    ink=INK, muted=MUTED, soft=SOFT, paper=PAPER, grid=_rgba(INK, .10), axis=_rgba(INK, .30),
                    accent=ACCENT, focal_index=(fi if multi else 0), overlay=overlay)
        def T(tx, ty, s, size=10, color=MUTED, anchor="middle", bold=False, ov=False):
            fw = ' font-weight="bold"' if bold else ""
            o.append(f'<text x="{tx:.1f}" y="{ty:.1f}" fill="{color}" font-size="{size}"{fw} '
                     f'font-family="{SANS}" text-anchor="{anchor}">{esc(s)}</text>')
            if ov:      # PowerPoint charts cannot draw this: it goes over the chart as a text box
                overlay.append(dict(t="text", x=round(tx, 1), y=round(ty, 1), text=s, size=size, color=color,
                                    anchor=anchor, bold=bold, mask=False, mono=False))
        legend_h = 22 if multi and kind not in ("pie", "doughnut") else 0

        if kind in ("pie", "doughnut"):
            vals = series[0][1]
            total = sum(vals) or 1
            lw_ = max([text_w(f"{c}  {fmt(v)} ({v/total*100:.0f}%)", 11) for c, v in zip(cats, vals)] + [60]) + 28
            r = min(h / 2 - 6, (w - lw_ - 24) / 2)
            cx, cy = x + (w - lw_ - 24) / 2, y + h / 2
            hole = 0.58 if kind == "doughnut" else 0
            ang = -math.pi / 2
            for i, v in enumerate(vals):
                a2 = ang + 2 * math.pi * v / total
                big = 1 if a2 - ang > math.pi else 0
                p = lambda rr, a: f"{cx + rr*math.cos(a):.2f},{cy + rr*math.sin(a):.2f}"  # noqa: E731
                if v >= total:
                    dpath = (f"M{cx-r},{cy} A{r},{r} 0 1 1 {cx+r},{cy} A{r},{r} 0 1 1 {cx-r},{cy} Z"
                             + (f" M{cx-r*hole},{cy} A{r*hole},{r*hole} 0 1 0 {cx+r*hole},{cy} A{r*hole},{r*hole} 0 1 0 {cx-r*hole},{cy} Z" if hole else ""))
                elif hole:
                    dpath = (f"M{p(r, ang)} A{r:.2f},{r:.2f} 0 {big} 1 {p(r, a2)} L{p(r*hole, a2)} "
                             f"A{r*hole:.2f},{r*hole:.2f} 0 {big} 0 {p(r*hole, ang)} Z")
                else:
                    dpath = f"M{cx:.2f},{cy:.2f} L{p(r, ang)} A{r:.2f},{r:.2f} 0 {big} 1 {p(r, a2)} Z"
                o.append(f'<path d="{dpath}" fill="{pt_col[i]}" fill-rule="evenodd" stroke="{PAPER}" stroke-width="1.5"/>')
                ang = a2
            lx = x + w - lw_
            ly = cy - (ncat * 22) / 2 + 15
            for i, (c, v) in enumerate(zip(cats, vals)):
                o.append(f'<rect x="{lx:.1f}" y="{ly + i*22 - 9:.1f}" width="10" height="10" rx="2" fill="{pt_col[i]}"/>')
                overlay.append(dict(t="rect", x=round(lx, 1), y=round(ly + i * 22 - 9, 1), w=10, h=10, rx=2, fill=pt_col[i]))
                T(lx + 18, ly + i * 22, f"{c}  {fmt(v)} ({v/total*100:.0f}%)", 11, ACCENT if i == fi else INK, "start", i == fi, ov=True)
            spec.update(plot=[round(cx - r, 2), round(cy - r, 2), round(2 * r, 2), round(2 * r, 2)],
                        legend=[round(lx, 2), round(ly - 15, 2), round(lw_, 2), ncat * 22], hole=hole)
        else:
            tops = ([sum(s[1][i] for s in series) for i in range(ncat)] if stacked and kind != "line"
                    else [max(s[1][i] for s in series) for i in range(ncat)])
            vmax, step = _nice(max(tops + [0]))
            ticks = [k * step for k in range(int(round(vmax / step)) + 1)]
            spec.update(vmax=vmax, step=step)
            if kind == "bar":
                ml = max(text_w(c, 10.5) for c in cats) + 12
                px, py, pw, ph = x + ml, y + 6, w - ml - 16 - (text_w(fmt(vmax), 10) + 6 if labels else 0), h - 6 - 20 - legend_h
                for tv in ticks:
                    gx = px + pw * tv / vmax
                    o.append(f'<path d="M{gx:.1f},{py} V{py+ph}" stroke="{_rgba(INK, .30) if tv == 0 else _rgba(INK, .10)}" stroke-width="{1 if tv == 0 else 0.8}"/>')
                    T(gx, py + ph + 14, fmt(tv), 9.5)
                pitch = ph / ncat
                bw = pitch * 0.62 / (1 if stacked else nser)
                for i, c in enumerate(cats):
                    T(px - 8, py + pitch * (i + .5) + 3.5, c, 10.5, INK, "end")
                    acc = 0.0
                    for k, (_, vals) in enumerate(series):
                        v = vals[i]
                        col = ser_col[k] if multi else pt_col[i]
                        by = py + pitch * i + pitch * 0.19 + (0 if stacked else bw * k)
                        bx = px + pw * acc / vmax
                        bl = pw * v / vmax
                        o.append(f'<rect x="{bx:.1f}" y="{by:.1f}" width="{bl:.1f}" height="{bw:.1f}" fill="{col}"/>')
                        if labels and not stacked:
                            T(bx + bl + 5, by + bw / 2 + 3.5, fmt(v), 10, col if col == ACCENT else MUTED, "start", col == ACCENT)
                        if stacked:
                            acc += v
                    if labels and stacked:
                        T(px + pw * acc / vmax + 5, py + pitch * (i + .5) + 3.5, fmt(acc), 10, MUTED, "start", ov=True)
            else:
                ml = text_w(fmt(vmax), 9.5) + 12
                px, py, pw, ph = x + ml, y + 16, w - ml - 8, h - 16 - 22 - legend_h
                for tv in ticks:
                    gy = py + ph - ph * tv / vmax
                    o.append(f'<path d="M{px},{gy:.1f} H{px+pw}" stroke="{_rgba(INK, .30) if tv == 0 else _rgba(INK, .10)}" stroke-width="{1 if tv == 0 else 0.8}"/>')
                    T(px - 6, gy + 3.5, fmt(tv), 9.5, MUTED, "end")
                pitch = pw / ncat
                for i, c in enumerate(cats):
                    T(px + pitch * (i + .5), py + ph + 15, c, 10.5, INK)
                if kind == "column":
                    bw = pitch * 0.62 / (1 if stacked else nser)
                    for i in range(ncat):
                        acc = 0.0
                        for k, (_, vals) in enumerate(series):
                            v = vals[i]
                            col = ser_col[k] if multi else pt_col[i]
                            bx = px + pitch * i + pitch * 0.19 + (0 if stacked else bw * k)
                            bh = ph * v / vmax
                            by = py + ph - ph * acc / vmax - bh
                            o.append(f'<rect x="{bx:.1f}" y="{by:.1f}" width="{bw:.1f}" height="{bh:.1f}" fill="{col}"/>')
                            if labels and not stacked:
                                T(bx + bw / 2, by - 4, fmt(v), 10, col if col == ACCENT else MUTED, "middle", col == ACCENT)
                            if stacked:
                                acc += v
                        if labels and stacked:
                            T(px + pitch * (i + .5), py + ph - ph * acc / vmax - 4, fmt(acc), 10, MUTED, ov=True)
                else:
                    for k, (_, vals) in enumerate(series):
                        is_f = ser_col[k] == ACCENT
                        pts = [(px + pitch * (i + .5), py + ph - ph * v / vmax) for i, v in enumerate(vals)]
                        o.append(f'<polyline points="{" ".join(f"{a:.1f},{b:.1f}" for a, b in pts)}" fill="none" '
                                 f'stroke="{ser_col[k]}" stroke-width="{2 if is_f else 1.4}" stroke-linejoin="round"/>')
                        if is_f:
                            for (a, b), v in zip(pts, vals):
                                o.append(f'<circle cx="{a:.1f}" cy="{b:.1f}" r="3.5" fill="{ser_col[k]}"/>')
                                if labels:
                                    T(a, b - 8, fmt(v), 10, ACCENT, "middle", True)
            spec.update(plot=[round(px, 2), round(py, 2), round(pw, 2), round(ph, 2)])
            if legend_h:                      # centred under the plot, where PowerPoint puts its legend
                total = sum(15 + text_w(n, 10.5) for n, _ in series) + 22 * (nser - 1)
                lx = lx0 = px + (pw - total) / 2
                ly = y + h - 6
                for (n, _), col in zip(series, ser_col):
                    o.append(f'<rect x="{lx:.1f}" y="{ly-9:.1f}" width="10" height="10" rx="2" fill="{col}"/>')
                    T(lx + 15, ly, n, 10.5, INK, "start")
                    lx += 15 + text_w(n, 10.5) + 22
                spec.update(legend=[round(lx0 - 12, 2), round(y + h - 21, 2), round(total + 24, 2), 20])
        self.extra.append(_rec("".join(o), spec))

    def spec(self):
        """What was drawn, for the PPTX builder. native=False when anything cannot be drawn as shapes."""
        items, native = [], bool(self.native)
        for layer in (self.zones, self.arrows, self.labels, self.nodes, self.extra):
            for s in layer:
                got = list(s.spec) if isinstance(s, _S) else _parse_simple(str(s))
                if got is None or any(i.get("t") == "raw" for i in got):
                    native = False
                    continue
                items += [dict(i) for i in got]
        nodes = [i for i in items if i["t"] == "node"]
        for k, n in enumerate(nodes):
            n["id"] = k
        for a in (i for i in items if i["t"] == "arrow"):
            a["start"], a["end"] = _attach(a["pts"][0], nodes), _attach(a["pts"][-1], nodes)
        return dict(v=1, slug=self.slug, w=self.w, h=self.h, title=self.title, native=native, paper=PAPER,
                    sans=SANS, mono=MONO, items=items if native else [])

    def render(self):
        markers = "".join(
            f'<marker id="{self.slug}-ar-{k}" markerWidth="8" markerHeight="6" refX="7" refY="3" '
            f'orient="auto"><polygon points="0 0, 8 3, 0 6" fill="{c}"/></marker>'
            for k, c in STROKES.items())
        meta = esc(json.dumps(self.spec(), ensure_ascii=False, separators=(",", ":")))
        return (f'<svg class="dg" viewBox="0 0 {self.w} {self.h}" role="img" '
                f'aria-labelledby="{self.slug}-title {self.slug}-desc" style="width:100%; height:auto; display:block;">'
                f'<title id="{self.slug}-title">{esc(self.title)}</title>'
                f'<desc id="{self.slug}-desc">{esc(self.desc)}</desc>'
                f'<metadata class="dg-spec">{meta}</metadata>'
                f'<defs>{markers}</defs>'
                + "".join(self.zones) + "".join(self.arrows) + "".join(self.labels)
                + "".join(self.nodes) + "".join(self.extra) + "</svg>")


def _attach(p, nodes, tol=2.0):
    """Which node edge a connector end touches: {node, side, site}. side 0 top, 1 left, 2 bottom,
    3 right (PowerPoint's rectangle connection points); site = the end sits on the edge midpoint."""
    x, y = p
    best = None
    for n in nodes:
        x0, y0, x1, y1 = n["x"], n["y"], n["x"] + n["w"], n["y"] + n["h"]
        if not (x0 - tol <= x <= x1 + tol and y0 - tol <= y <= y1 + tol):
            continue
        for side, dist, mid in ((0, abs(y - y0), abs(x - (x0 + x1) / 2)), (2, abs(y - y1), abs(x - (x0 + x1) / 2)),
                                (1, abs(x - x0), abs(y - (y0 + y1) / 2)), (3, abs(x - x1), abs(y - (y0 + y1) / 2))):
            if dist <= tol and (best is None or dist < best[0]):
                best = (dist, dict(node=n["id"], side=side, site=mid <= tol))
    return best[1] if best else None


# ---- path helpers: straight runs and single/double bends with r=8 corners ----
def _s(a, b):
    return 1 if b > a else -1


def H(x1, y, x2):
    return f"M{x1},{y} H{x2}"


def V(x, y1, y2):
    return f"M{x},{y1} V{y2}"


def hv(x1, y1, x2, y2):
    """horizontal, then vertical."""
    sx, sy = _s(x1, x2), _s(y1, y2)
    return f"M{x1},{y1} H{x2-8*sx} Q{x2},{y1} {x2},{y1+8*sy} V{y2}"


def vh(x1, y1, x2, y2):
    """vertical, then horizontal."""
    sx, sy = _s(x1, x2), _s(y1, y2)
    return f"M{x1},{y1} V{y2-8*sy} Q{x1},{y2} {x1+8*sx},{y2} H{x2}"


def vhv(x1, y1, x2, y2, my):
    """vertical to my, across, vertical again (fan-out from one node to a row)."""
    sx, s1, s2 = _s(x1, x2), _s(y1, my), _s(my, y2)
    return (f"M{x1},{y1} V{my-8*s1} Q{x1},{my} {x1+8*sx},{my} H{x2-8*sx} "
            f"Q{x2},{my} {x2},{my+8*s2} V{y2}")


def hvh(x1, y1, x2, y2, mx):
    """horizontal to mx, vertical, horizontal again (fan-in from a column)."""
    sy, s1, s2 = _s(y1, y2), _s(x1, mx), _s(mx, x2)
    return (f"M{x1},{y1} H{mx-8*s1} Q{mx},{y1} {mx},{y1+8*sy} V{y2-8*sy} "
            f"Q{mx},{y2} {mx+8*s2},{y2} H{x2}")


def inject(path, diagrams, required=False):
    """Replace every <!--DIAG:name-->...<!--/DIAG:name--> block in one HTML file.
    diagrams = {name: function returning svg}. required=True fails on a missing marker."""
    path = Path(path)
    html = path.read_text(encoding="utf-8")
    n = 0
    for name, fn in diagrams.items():
        pat = re.compile(rf"(<!--DIAG:{name}-->).*?(<!--/DIAG:{name}-->)", re.S)
        if not pat.search(html):
            if required:
                raise SystemExit(f"marker for {name} not found in {path.name}")
            continue
        html = pat.sub(lambda m: m.group(1) + fn() + m.group(2), html)
        n += 1
    path.write_text(html, encoding="utf-8")
    print(f"wrote {n} diagrams into {path.name}")
    return n
