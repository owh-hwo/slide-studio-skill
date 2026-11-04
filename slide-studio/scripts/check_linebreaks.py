"""List every soft line break inside slide text, with context, so mid-word breaks can be spotted.

Chromium breaks Thai with a dictionary, so loanwords and compounds (โปรเจ|กต์, ข้อผิด|พลาด,
ผู้รับผิด|ชอบ) can wrap mid-word. This loads the deck in headless Chrome, activates each slide,
walks every text node outside notes/SVG and prints each wrap point as  …before|after… .
Fix a bad break by wrapping the word in <span class="nb">…</span> with .nb{white-space:nowrap}
(slide text only, never notes or SVG; the text stays grep-able), then re-run.

    python check_linebreaks.py "<deck>.html" [--slide N]

Exit code 0 always; read the list. A break at a space or a phrase boundary is fine.
"""
import argparse
import html
import json
import re
import subprocess
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from chrome import HEADLESS  # noqa: E402

PROBE = r"""
<script>
window.addEventListener('load', () => setTimeout(() => {
  const out = [];
  const boxes = [...document.querySelectorAll('.deck > .slide')];
  boxes.forEach((box, i) => {
    boxes.forEach(b => b.classList.remove('is-active')); box.classList.add('is-active');
    const walker = document.createTreeWalker(box, NodeFilter.SHOW_TEXT);
    let n;
    while ((n = walker.nextNode())) {
      if (n.parentElement.closest('aside.notes, .notes, svg, script, style')) continue;
      const t = n.textContent; if (!t.trim()) continue;
      const cs = getComputedStyle(n.parentElement);
      if (cs.display === 'none' || cs.visibility === 'hidden') continue;
      let prevTop = null;
      for (let k = 0; k < t.length; k++) {
        const r = document.createRange(); r.setStart(n, k); r.setEnd(n, k + 1);
        const rects = r.getClientRects(); if (!rects.length) continue;
        const rc = rects[0]; if (rc.width < 0.5) continue;
        if (prevTop !== null && rc.top > prevTop + 4) {
          out.push({slide: i + 1, el: n.parentElement.tagName.toLowerCase() + '.' + (n.parentElement.className || ''),
                    before: t.slice(Math.max(0, k - 14), k), after: t.slice(k, k + 14)});
        }
        prevTop = rc.top;
      }
    }
  });
  const pre = document.createElement('pre'); pre.id = 'LBPROBE'; pre.textContent = JSON.stringify(out); document.body.appendChild(pre);
}, 1500));
</script>
"""


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("file")
    ap.add_argument("--slide", type=int, default=None, help="only report this slide number")
    a = ap.parse_args()
    src = Path(a.file).resolve()
    text = src.read_text(encoding="utf-8")
    tmp = src.with_name(".lb-probe-" + src.name)
    tmp.write_text(text.replace("</body>", PROBE + "</body>"), encoding="utf-8")
    try:
        res = subprocess.run([*HEADLESS, "--window-size=1920,1080", "--virtual-time-budget=6000",
                              "--dump-dom", tmp.as_uri()], capture_output=True, text=True, encoding="utf-8", timeout=180)
    finally:
        tmp.unlink(missing_ok=True)
    m = re.search(r'<pre id="LBPROBE">(.*?)</pre>', res.stdout, re.S)
    if not m:
        print("probe did not run")
        return 2
    rows = json.loads(html.unescape(m.group(1)))
    if a.slide:
        rows = [r for r in rows if r["slide"] == a.slide]
    print(f"{src.name}: {len(rows)} soft breaks")
    for r in rows:
        print(f"  {r['slide']:>2} {r['el'][:18]:<18} …{r['before']}|{r['after']}…")
    return 0


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    sys.exit(main())
