# Verify and export

## The loop (after every batch of edits)

```bash
S=~/.claude/skills/slide-studio/scripts                 # elsewhere (claude.ai): <folder of SKILL.md>/scripts
python $S/env_check.py                                    # once per new machine; --install fetches what is missing
python $S/check_overflow.py "<Deck>.html"                 # deck: also checks the footer rule gap
python $S/check_overflow.py "<Deck> Handout.html"         # if there is a handout
python $S/render_slides.py "<Deck>.html" <tmp>/r [first last]
```

`check_overflow.py` reports three things: content clipped by the slide, an element clipping
itself, and content crossing or touching the footer rule (the `.take` strip is the usual
culprit; normal position is 16px above the rule). Exit code 1 = fix before moving on.

It also lists **half-empty slides** under "look": the body ends more than 300px (about half the
body area) above the takeaway. These do not fail the run, but each one needs a decision: add
`roomy` to the `<section>` (KPI tiles, compare cards, big tables, numbered grids, principles;
see components.md), switch to a pattern that fills the space, add content the brief supports, or
merge with a neighbouring slide. Leave it only when the space is deliberate (a single quote, one
big number) and say so in chat. Re-run after `roomy`: it can push a full slide into overflow.

Then LOOK: `python $S/contact_sheet.py <tmp>/r` writes `<tmp>/r/sheet.png` (all slides as
thumbnails, 3 per row). Read it, then open single slides at full size for anything doubtful.

## Look checklist

- Title: at most two lines, no one-word orphan line, agrees with the body.
- Body: nothing clipped; no half-empty slide (every "look" line from check_overflow handled);
  table rows readable; numbers aligned right.
- Across slides: every number, date and name that appears on more than one slide (cover,
  agenda, tables, takeaways, the ask, next steps) is the same everywhere. Check each one; a
  milestone moved on one slide and not on another is the classic error.
- Takeaway: present on every content slide, one line where possible.
- Kicker and chips: the right section is highlighted.
- Diagrams: text readable at slide size, labels off the lines, ≤ 2 accent elements.
- PPTX (side-by-side sheet): same line breaks in titles, nothing shifted, connectors end on their
  nodes, charts show the same numbers; no slide is one big picture.
- Footer: page numbers run 1..N; logos present on light and dark slides.
- Notes: present on every slide that needs explanation.

## Sizing

Sum `data-min` and compare with the slot in the brief:

```bash
python -c "import re,sys;s=open(sys.argv[1],encoding='utf-8').read();print(sum(map(int,re.findall(r'data-min=\"(\d+)\"',s))))" "<Deck>.html"
```

## Handout

Print to PDF and check the page count equals the number of `.page` sections:

```bash
"<chrome>" --headless=new --no-pdf-header-footer --print-to-pdf=out.pdf "<file:// URI>"
```

Build the URI with `pathlib.Path(f).resolve().as_uri()` (paths with spaces and Thai names).
Count with `pypdf`; look at pages with `pypdfium2` (`PdfDocument(p)[i].render(scale=1.2).to_pil()`).

## Export

```bash
python $S/build_pptx.py "<Deck>.html" --verify --png <tmp>/ppt   # native PPTX next to the deck, checked in PowerPoint
python $S/contact_sheet.py <tmp>/r --beside <tmp>/ppt            # <tmp>/r/sheet-beside-N.png: HTML left, PPTX right
python $S/check_pptx.py "<Deck>.html" [--png <tmp>/ppt]          # the same check later, without rebuilding
```

The PPTX holds native objects (title placeholder, text boxes, shapes, tables, glued connectors,
charts) plus the notes. Options: `--template client.pptx [--layout "Name"] [--template-art]`
(themes.md), `--no-notes`, `--no-embed`, `--picture` (one picture per slide, the old output),
`-o out.pptx`.

### PPTX checks (needs PowerPoint on Windows)

PowerPoint lays the text out again, so the HTML checks do not cover the PPTX. `--verify` /
`check_pptx.py` open the file in PowerPoint without a window and report:

- **overflow** (exit code 1): text taller or wider than its box, or a table row that has to grow.
  Shorten the text in the HTML (or give the box more room), rebuild.
- **more lines**: PowerPoint needed more lines than Chrome but the box still holds them. Look.
- **breaks at another place**: same line count, different break (Thai word breaking differs).
  Look at that slide in the side-by-side sheet; fix a bad break in the HTML with
  `<span class="nb">` or by rewording, never by editing the PPTX.
- which fonts are embedded, and that the file opened without a repair prompt.

Then look at the side-by-side sheet for every slide: positions, colours, connector routes, chart
styling. A diagram that looks worse as shapes gets `native=False` in `diagrams.py` (it becomes a
picture in its own box); re-run `diagrams.py` and rebuild.

Without PowerPoint (claude.ai, macOS without it, Linux) the build still writes the native PPTX,
but skips embedding and the check and says so. Then tell the user, in chat: the PPTX was not
opened in PowerPoint here; the fonts are not embedded, so install Sarabun on the presenting
computer or re-save once with File > Options > Save > Embed fonts in the file; and narrow Thai
text boxes need a look. On macOS with PowerPoint only the slide PNGs are made (fonts are
installed for the user, not embedded).

PowerPoint manners (the scripts follow them; do the same by hand): the user may have PowerPoint
open. Never close a presentation you did not open, never quit a PowerPoint that was already
running, never kill the process. A lock file in the temp folder keeps two builds apart.

The PDF from `render_slides.py` is one slide per page. Present from Chrome: S presenter window
(allow pop-ups), F fullscreen, O overview; Ctrl+P prints one slide per page.

## Known traps

- **Blank screenshots**: never screenshot `deck.html#/N`; the fade transition is caught
  half-way. The scripts use `?preview=N`, which shows one slide without transition.
- **"cannot write ...pptx: it is open in PowerPoint"** from build_pptx (a `~$` lock file shows
  it). Ask the user to close it and re-run.
- **PowerPoint asks to repair the PPTX**, then shows only thumbnails: a PPTX built before v1.2.1 that
  has a diagram node with no text (`name=[]`). Update the skill and rebuild. Since v1.2.1 the build
  stops with "not written: text body without a paragraph" rather than deliver such a file.
- **PPTX edits are lost on rebuild**: the HTML is the source. Edits made in PowerPoint must be
  carried back into the HTML by hand.
- **Old decks**: a deck made before v1.2.0 has an old `diagrams/dg.py`, so its diagrams have no
  dg-spec and come out as pictures. Re-run `new_deck.py` on the folder (it refreshes `dg.py`,
  keeps the deck) and `diagrams.py`, then build.
- **A font installed during the build** is not seen by a PowerPoint that was already open: the
  check then measures a fallback font. Ask the user to restart PowerPoint and run `check_pptx.py`.
- **Fonts**: a Google font that fails to load falls back silently and changes line breaks;
  re-run the overflow check after any font change.
- **Thai in shell one-liners**: `python -c "..."` with Thai text can be mangled by the shell;
  write a script file or use a quoted heredoc, and set `PYTHONIOENCODING=utf-8` to print Thai.
- **Large heredocs** (over ~8 KB) can fail in some shells; write big files with the file tool.
- **Diagram colours** are baked into the SVG: after a theme change re-run `diagrams.py`.
- **Chrome not found**: set the `CHROME` environment variable to the browser binary, or run
  `python $S/env_check.py --install` (Playwright Chromium). On Linux the scripts add
  `--no-sandbox --disable-dev-shm-usage`; add them yourself when calling Chrome by hand (handout PDF).
- **Red banner "เนื้อหาล้น/ถูกตัด"** when the deck is opened in a browser: `studio.js` found a
  slide that clips or crosses the footer rule. It is a quick check; `check_overflow.py` is the
  real one (it also flags content within 10px of the rule). Hide it per deck with
  `<body data-overflow-check="off">`.
