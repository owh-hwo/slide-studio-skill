"""Dump the words of a deck (or handout) to Markdown, one block per slide, for a language pass.

    python deck_text.py "<Deck>.html" [out.md]     # default: <Deck>.text.md next to the deck

Each slide becomes "## <n> · <data-title>" followed by its lines, each tagged with its role
(kicker:, title:, lead:, body:, take:, notes:), so a style checker's line numbers lead straight
back to a slide and an element. Skipped: SVG diagrams, footers, page numbers, the section chips
(.prog) and the takeaway label (.lbl). Edit the HTML, never this file.
"""
import re
import sys
from html.parser import HTMLParser
from pathlib import Path

ROLE = {"kicker": "kicker", "title": "title", "lead": "lead", "sub": "lead", "take": "take"}
SKIP_TAGS = {"svg", "script", "style", "footer"}
SKIP_CLASSES = {"foot", "lbl", "prog", "pg"}
BLOCK = {"p", "li", "h1", "h2", "h3", "h4", "td", "th", "div", "aside", "section", "tr", "dt", "dd",
         "figcaption", "ul", "ol", "table"}
INLINE_TEXT = {"p", "li", "td", "th", "h1", "h2", "h3", "h4", "dd", "dt"}  # spans inside these are words
VOID = {"br", "img", "meta", "link", "input", "hr", "wbr"}


class Deck(HTMLParser):
    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.slides, self.stack, self.cur = [], [], None

    def skipping(self):
        return any(t in SKIP_TAGS or SKIP_CLASSES & c for t, c in self.stack)

    def role(self):
        for tag, cls in reversed(self.stack):
            if "notes" in cls or tag == "aside":
                return "notes"
            for c in cls:
                if c in ROLE:
                    return ROLE[c]
            if tag in ("h1", "h2"):
                return "title"
        return "body"

    @staticmethod
    def splits(tag, cls, parent):
        """Block elements end a line; a span does too unless it is a plain span inside running text."""
        if tag in BLOCK:
            return True
        return tag == "span" and (bool(cls) or parent not in INLINE_TEXT)

    def flush(self):
        if self.cur is not None:
            text = " ".join(self.cur["buf"].split())
            if text:
                self.cur["lines"].append((self.role(), text))
            self.cur["buf"] = ""

    def handle_starttag(self, tag, attrs):
        a = dict(attrs)
        cls = set((a.get("class") or "").split())
        if tag == "section" and cls & {"slide", "page"}:
            self.flush()
            self.stack = []
            self.cur = {"title": a.get("data-title", ""), "lines": [], "buf": ""}
            self.slides.append(self.cur)
        if tag == "br":
            self.flush()
        if tag in VOID:
            return
        if self.splits(tag, cls, self.stack[-1][0] if self.stack else ""):
            self.flush()
        self.stack.append((tag, cls))

    def handle_endtag(self, tag):
        if not any(t == tag for t, _ in self.stack):
            return
        while self.stack:
            t, cls = self.stack[-1]
            if self.splits(t, cls, self.stack[-2][0] if len(self.stack) > 1 else ""):
                self.flush()
            self.stack.pop()
            if t == tag:
                break

    def handle_data(self, data):
        if self.cur is not None and not self.skipping():
            self.cur["buf"] += data


def main():
    src = Path(sys.argv[1])
    out = Path(sys.argv[2]) if len(sys.argv) > 2 else src.with_suffix(".text.md")
    p = Deck()
    p.feed(src.read_text(encoding="utf-8"))
    p.flush()
    rows = []
    for i, s in enumerate(p.slides, 1):
        rows.append(f"## {i}" + (f" · {s['title']}" if s["title"] else ""))
        rows += [f"{r}: {t}" for r, t in s["lines"]]
        rows.append("")
    out.write_text("\n".join(rows), encoding="utf-8")
    print(f"{src.name}: {len(p.slides)} slides -> {out}")


if __name__ == "__main__":
    main()
