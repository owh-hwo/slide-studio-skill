# Diagrams in decks

The whole diagram-design skill is bundled in `references/diagram/` (`DIAGRAM-DESIGN.md` is its
original SKILL.md; 42 `type-*.md` layout references; primitives, semantic patterns, layout
budget). In a deck you use its **judgement and grammar**, drawn with this skill's `dg.py` in
the deck's theme. Its style-guide gate and onboarding do not apply: the deck theme is the
style guide.

## When to draw

Ask diagram-design's question: would the reader learn more from this than from a sentence
or a 3-column table? If a table says it, use the table. Good deck diagrams: architecture and
integration, process and handoffs, before / after, data flow, hierarchy, timelines.

## Choosing the type

1. Open `references/diagram/DIAGRAM-DESIGN.md` §3 and pick the visual type (and the semantic
   pattern if behaviour carries the meaning).
2. Read that `type-*.md` for its layout grammar, and `layout-budget.md` for the complexity
   budget. Skip their HTML-template and export sections; `dg.py` replaces them.
3. State the plan in one line to the user when the diagram is central to the deck.

## Drawing with dg.py

`diagrams/diagrams.py` in the project (from the template) loads the theme and defines one
function per diagram:

```python
def d_flow():
    d = D("flow", 1032, 300, "short title", "one-sentence description for screen readers")
    d.zone(0, 10, 420, 280, "สาขา")                       # boundaries first
    d.arrow(H(200, 150, 252), "muted")                   # connectors before nodes
    d.label(226, 150, "ทุกคืน", "above")                 # masked label, 8px off the line
    d.node(0, 112, 200, 76, "ระบบ HIS", "ส่งรายการขาย", "input")
    d.node(252, 100, 192, 100, "ERP", "ฐานข้อมูลเดียว", "focal", tag="ERP")
    return d.render()

DIAGRAMS = {"flow": d_flow}
```

- Canvas: width 1032 (viewBox units); height to fit. In the slide `.dgwrap` scales it to the
  free body height (about 1.6x), so 13-unit text shows at about 21px. Keep text ≥ 10 units.
- Node kinds (theme-mapped): `backend` default, `focal` the one thing the slide is about
  (max 2), `store`, `external`, `input`, `link` (integration), `dark` (end result),
  `optional` (dashed: future / manual / not built).
- Connectors: `H`, `V`, `hv`, `vh`, `vhv`, `hvh` give orthogonal paths with r=8 corners.
  Kinds `muted` (default), `link`, `accent` (max 2 per diagram). `dashed=True` for manual or
  planned flows.
- Budget: about 9 nodes; more is two diagrams (overview + detail). Delete before adding.
- Thai widths: `text_w()` ignores combining marks; leave 16 units of padding inside nodes.
- Data charts: use `d.chart()` (next section). It draws the SVG and carries the data, so the
  PPTX gets a real chart.
- For other chart and timeline types (waterfall, Gantt, radar...), write the SVG elements into
  `d.extra` following the type reference. Take colours from the live palette `C` (`C.ink`,
  `C.muted`, `C.soft`, `C.accent`, `C.accent_tint`, `C.link`, `C.paper`, `C.sans`). Do not
  `from dg import INK`: that copies the default colour before the theme loads.
- Axis labels and annotations: `d.text(x, y, "...", mask=True)` keeps them readable over
  grid lines.

## Charts: d.chart()

```python
d = D("sales", 1032, 330, "ยอดขายรายไตรมาส", "ยอดขายสี่ไตรมาส ไตรมาส 3 สูงสุด")
d.text(0, 14, "ยอดขาย (ล้านบาท)", 12, C.ink, bold=True)                 # the chart has no title of its own
d.chart("column", ["Q1", "Q2", "Q3", "Q4"], [12.4, 15.1, 19.8, 17.2],
        x=0, y=24, w=480, h=306, focal="Q3", decimals=1)
d.chart("column", ["Q1", "Q2", "Q3", "Q4"], [("North", [5, 7, 9, 8]), ("South", [7, 8, 10, 9])],
        x=540, y=24, w=492, h=306, focal="North")
```

| Argument | Meaning |
|---|---|
| `kind` | `"column"`, `"bar"` (horizontal, for long category names), `"line"`, `"pie"`, `"doughnut"` |
| `categories` | labels of the category axis, or the slices |
| `series` | `[("name", [values]), ...]`; a plain list of numbers is one unnamed series |
| `x, y, w, h` | box inside the canvas (default: all of it); two charts can share one diagram |
| `stacked=True` | column / bar: stack the series (totals are printed) |
| `focal` | what gets the accent colour: a category (one series, pie) or a series name (several) |
| `decimals`, `unit` | digits after the point and a suffix on value labels (`unit="%"`) |
| `labels=False` | hide the value labels |

Rules from `references/diagram/type-bar.md` and `type-line.md` still hold: the value axis starts
at 0, 4 to 8 bars, at most 5 lines, one focal item (the second series takes the second accent,
the rest are greys), no 3-D. The slide title states the finding; `d.text` above the chart names
the measure and unit.

## What the PPTX gets

`build_pptx.py` reads a record that `dg.py` writes into each SVG (`<metadata class="dg-spec">`).

| Drawn with | In the PPTX |
|---|---|
| `zone`, `node`, `label`, `text` | shapes: text inside the node, zone label notched into the edge, labels with a paper fill; one group per diagram, shapes named `Node: ...`, `Zone: ...` |
| `arrow` with `H`, `V`, `hv`, `vh`, `vhv`, `hvh` | connectors (`Connector: A → B`). An end that sits on the **middle of a node edge** is glued, so it follows the node when someone moves it. Corners are square and arrowheads a little shorter in PowerPoint (its largest preset) |
| an arrow path PowerPoint has no connector for | a freeform line with the same points and round corners (not glued) |
| `chart` | a native chart with its data (right-click > Edit Data), theme colours, the deck font |
| plain `<rect>`, `<circle>`, `<line>`, `<text>`, straight `<path>` appended to `d.extra` | shapes, lines and text boxes |
| anything else in `d.extra` (curves, arcs, transforms, gradients, markers) | the whole diagram becomes a **picture** in its box |
| `D(..., native=False)` | a picture, by choice |

The rule for `d.extra`: only plain `<rect>`, `<circle>`, `<line>`, `<text>` and `<path>` made of
straight runs (`M`, `H`, `V`, `L`, and the `Q` corners the helpers make) are read, with plain
attributes (no `transform`, `style`, `class`, `marker`, `url(...)`). One element outside that
list turns the whole diagram into a picture. Nothing else in the SVG is parsed.

So: end arrows on the middle of node edges when you can (fan-in and fan-out with `hvh` / `vhv`
do this), prefer the primitives over raw SVG, and keep raw SVG to simple shapes. Check the result
on the side-by-side sheet (verify.md); if a diagram reads worse as shapes, set `native=False`.

## Placing and injecting

Put `<div class="dgwrap"><!--DIAG:flow--><!--/DIAG:flow--></div>` in the slide body (and in the
handout, same marker, if it shows the diagram). Run `python diagrams.py` from `diagrams/`: it
injects into every `.html` in the project. Never edit between the markers by hand.

## Checking

- Render the slide and look: labels clear of lines, no text over node edges, arrows end at
  node borders, one or two accents only.
- `scripts/diagram_self_check.py` is diagram-design's checker for **standalone** diagram pages
  (one diagram per HTML file, its own controls script). It fails on any deck by design; use it
  only when the user asks for a standalone diagram file built the diagram-design way.
