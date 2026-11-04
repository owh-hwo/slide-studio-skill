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
python $S/build_pptx.py "<Deck>.html"     # PPTX next to the deck; one picture per slide + notes
```

The PDF from `render_slides.py` is one slide per page. Present from Chrome: S presenter window
(allow pop-ups), F fullscreen, O overview; Ctrl+P prints one slide per page.

## Known traps

- **Blank screenshots**: never screenshot `deck.html#/N`; the fade transition is caught
  half-way. The scripts use `?preview=N`, which shows one slide without transition.
- **PermissionError from build_pptx** = the .pptx is open in PowerPoint (a `~$` lock file
  shows it). Close it and re-run.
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
