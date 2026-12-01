"""Use a locally installed PowerPoint for what python-pptx cannot do (used by build_pptx.py, check_pptx.py).

  - re-save a .pptx with its TrueType fonts embedded
  - count the lines PowerPoint really lays out in every text frame and table cell
  - export every slide to PNG, to compare with the HTML render

Windows: PowerShell + COM (nothing to install; works with or without pywin32).
macOS: PNG export through AppleScript only; fonts are installed, embedding and line counts are not automated.

Manners, because the user may have PowerPoint open with their own work:
  - only the presentation this script opened is closed; PowerPoint is quit only when this script
    started it and nothing else is open; the process is never killed
  - the presentation opens without a window
  - a lock file keeps two builds from driving PowerPoint at the same time
"""
import json
import os
import shutil
import subprocess
import sys
import tempfile
import time
from pathlib import Path

LOCK = Path(tempfile.gettempdir()) / "slide-studio-powerpoint.lock"

PS1 = r"""
param([string]$JobPath)
$ErrorActionPreference = 'Stop'
$job = Get-Content -LiteralPath $JobPath -Raw -Encoding UTF8 | ConvertFrom-Json
$result = @{ ok = $false; slides = 0; shapes = $null; fonts = $null; saved = $false; started = $false }
$list = New-Object System.Collections.ArrayList
$wasRunning = @(Get-Process -Name POWERPNT -ErrorAction SilentlyContinue).Count -gt 0
$result.started = -not $wasRunning
$app = $null; $pres = $null

function Add-Frame($slideNo, $name, $id, $tf, $w, $h, $row, $col, $rowH) {
  if ($tf.HasText -ne -1) { return }
  $tr = $tf.TextRange
  $lines = 0
  try { $lines = $tr.Lines().Count } catch { $lines = -1 }
  $starts = New-Object System.Collections.ArrayList
  if ($lines -gt 1) {
    for ($i = 1; $i -le $lines; $i++) {
      try { $t = [string]$tr.Lines($i, 1).Text; if ($t.Length -gt 24) { $t = $t.Substring(0, 24) }; [void]$starts.Add($t) } catch {}
    }
  }
  [void]$list.Add(@{ slide = $slideNo; name = $name; id = $id; lines = $lines; starts = $starts;
    bh = [double]$tr.BoundHeight; bw = [double]$tr.BoundWidth; bt = [double]$tr.BoundTop; bl = [double]$tr.BoundLeft;
    w = [double]$w; h = [double]$h; mt = [double]$tf.MarginTop; mb = [double]$tf.MarginBottom;
    ml = [double]$tf.MarginLeft; mr = [double]$tf.MarginRight; wrap = [int]$tf.WordWrap; row = $row; col = $col; rowh = [double]$rowH })
}
function Add-Shape($sh, $slideNo) {
  if ($sh.Type -eq 6) { foreach ($g in $sh.GroupItems) { Add-Shape $g $slideNo }; return }
  if ($sh.HasTable -eq -1) {
    $t = $sh.Table
    for ($r = 1; $r -le $t.Rows.Count; $r++) {
      $rh = $t.Rows.Item($r).Height
      for ($c = 1; $c -le $t.Columns.Count; $c++) {
        $cs = $t.Cell($r, $c).Shape
        Add-Frame $slideNo $sh.Name $sh.Id $cs.TextFrame $cs.Width $cs.Height $r $c $rh
      }
    }
    return
  }
  if ($sh.HasTextFrame -eq -1) { Add-Frame $slideNo $sh.Name $sh.Id $sh.TextFrame $sh.Width $sh.Height 0 0 0 }
}

try {
  $app = New-Object -ComObject PowerPoint.Application
  $pres = $app.Presentations.Open($job.src, -1, 0, 0)
  if ($job.save_as) {
    $embed = 0; if ($job.embed) { $embed = -1 }
    $pres.SaveAs($job.save_as, 24, $embed)
    $result.saved = $true
  }
  $result.slides = $pres.Slides.Count
  $fonts = New-Object System.Collections.ArrayList
  foreach ($f in $pres.Fonts) { [void]$fonts.Add(@{ name = $f.Name; embedded = [int]$f.Embedded; embeddable = [int]$f.Embeddable }) }
  $result.fonts = $fonts
  if ($job.measure) {
    foreach ($s in $pres.Slides) { foreach ($sh in $s.Shapes) { Add-Shape $sh $s.SlideIndex } }
    $result.shapes = $list
  }
  if ($job.png_dir) {
    foreach ($s in $pres.Slides) {
      $s.Export((Join-Path $job.png_dir ('slide-{0:d2}.png' -f $s.SlideIndex)), 'PNG', [int]$job.png_w, [int]$job.png_h)
    }
  }
  $result.ok = $true
} catch {
  $result.error = $_.Exception.Message
} finally {
  if ($pres) { try { $pres.Close() } catch {} }
  if ($app -and -not $wasRunning) { try { if ($app.Presentations.Count -eq 0) { $app.Quit() } } catch {} }
  if ($pres) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($pres) }
  if ($app) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app) }
  [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
$json = $result | ConvertTo-Json -Depth 6 -Compress
[IO.File]::WriteAllText($job.out, $json, (New-Object Text.UTF8Encoding($false)))
"""


def available():
    """True when PowerPoint can be driven on this machine."""
    if sys.platform == "win32":
        try:
            import winreg
            winreg.CloseKey(winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"PowerPoint.Application"))
            return True
        except OSError:
            return False
    if sys.platform == "darwin":
        return Path("/Applications/Microsoft PowerPoint.app").exists()
    return False


def _win_font_names():
    import winreg
    names = set()
    for hive in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
        try:
            with winreg.OpenKey(hive, r"Software\Microsoft\Windows NT\CurrentVersion\Fonts") as k:
                for i in range(winreg.QueryInfoKey(k)[1]):
                    v = winreg.EnumValue(k, i)
                    names.add(v[0].lower())
                    names.add(os.path.basename(str(v[1])).lower())
        except OSError:
            pass
    return names


def install_fonts(font_dir, family="Sarabun"):
    """Install the bundled TTFs for this user when the family is missing. Returns a status line."""
    files = sorted(Path(font_dir).glob(f"{family}-*.ttf"))
    if not files:
        return f"fonts: no {family} TTF files in {font_dir}"
    if sys.platform == "win32":
        have = _win_font_names()
        missing = [f for f in files if f.name.lower() not in have
                   and not any(n.startswith(f.stem.replace("-", " ").lower()) for n in have)]
        if not missing:
            return f"fonts: {family} is installed"
        import ctypes
        import winreg
        dest = Path(os.environ.get("LOCALAPPDATA", str(Path.home() / "AppData" / "Local"))) / "Microsoft" / "Windows" / "Fonts"
        dest.mkdir(parents=True, exist_ok=True)
        with winreg.CreateKey(winreg.HKEY_CURRENT_USER, r"Software\Microsoft\Windows NT\CurrentVersion\Fonts") as k:
            for f in missing:
                target = dest / f.name
                if not target.exists():
                    shutil.copyfile(f, target)
                winreg.SetValueEx(k, f"{f.stem.replace('-', ' ')} (TrueType)", 0, winreg.REG_SZ, str(target))
                ctypes.windll.gdi32.AddFontResourceW(str(target))
        try:
            ctypes.windll.user32.SendMessageTimeoutW(0xFFFF, 0x001D, 0, 0, 0x0002, 1000, None)   # WM_FONTCHANGE
        except Exception:  # noqa: BLE001
            pass
        return (f"fonts: installed {family} for this user ({len(missing)} files in {dest}). "
                "A PowerPoint that was already open sees it after a restart")
    if sys.platform == "darwin":
        dest = Path.home() / "Library" / "Fonts"
        dest.mkdir(parents=True, exist_ok=True)
        new = [f for f in files if not (dest / f.name).exists() and not (Path("/Library/Fonts") / f.name).exists()]
        for f in new:
            shutil.copyfile(f, dest / f.name)
        return f"fonts: installed {family} for this user ({len(new)} files)" if new else f"fonts: {family} is installed"
    return f"fonts: install {family} by hand on this system (files in {font_dir})"


class _Lock:
    def __init__(self, wait=300):
        self.wait = wait

    def __enter__(self):
        end = time.time() + self.wait
        while True:
            try:
                fd = os.open(str(LOCK), os.O_CREAT | os.O_EXCL | os.O_WRONLY)
                os.write(fd, str(os.getpid()).encode())
                os.close(fd)
                return self
            except FileExistsError:
                try:
                    if time.time() - LOCK.stat().st_mtime > 1200:      # left behind by a crashed build
                        LOCK.unlink()
                        continue
                except OSError:
                    continue
                if time.time() > end:
                    raise SystemExit(f"another slide-studio build is using PowerPoint (lock file {LOCK}); try again when it is done")
                time.sleep(2)

    def __exit__(self, *exc):
        try:
            LOCK.unlink()
        except OSError:
            pass


def run(src, save_as=None, embed=False, measure=False, png_dir=None, png_size=(1920, 1080), timeout=900):
    """Open `src` in PowerPoint (no window) and do the asked steps. Returns a dict with ok / error,
    slides, saved, fonts [{name, embedded}], shapes [{slide, name, lines, bh, ...}] when measure."""
    if not available():
        return {"ok": False, "error": "PowerPoint is not installed"}
    src = Path(src).resolve()
    if png_dir:
        Path(png_dir).mkdir(parents=True, exist_ok=True)
    with _Lock():
        if sys.platform == "win32":
            with tempfile.TemporaryDirectory() as tmp:
                tmp = Path(tmp)
                job = {"src": str(src), "save_as": str(Path(save_as).resolve()) if save_as else "", "embed": bool(embed),
                       "measure": bool(measure), "png_dir": str(Path(png_dir).resolve()) if png_dir else "",
                       "png_w": png_size[0], "png_h": png_size[1], "out": str(tmp / "result.json")}
                (tmp / "job.json").write_text(json.dumps(job, ensure_ascii=False), encoding="utf-8-sig")
                (tmp / "job.ps1").write_text(PS1, encoding="ascii")
                try:
                    proc = subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass",
                                           "-File", str(tmp / "job.ps1"), str(tmp / "job.json")],
                                          capture_output=True, text=True, timeout=timeout)
                except subprocess.TimeoutExpired:
                    return {"ok": False, "error": f"PowerPoint did not answer within {timeout}s (a dialog may be open in PowerPoint)"}
                out = tmp / "result.json"
                if not out.exists():
                    return {"ok": False, "error": "PowerPoint automation failed: " + (proc.stderr or proc.stdout or "").strip()[-400:]}
                return json.loads(out.read_text(encoding="utf-8-sig"))
        return _run_mac(src, save_as, png_dir)


def _run_mac(src, save_as, png_dir):
    """macOS: slide PNGs through AppleScript. Embedding fonts and counting lines are not automated."""
    if save_as:
        shutil.copyfile(src, save_as)
    res = {"ok": True, "saved": bool(save_as), "embedded": False, "shapes": None, "fonts": None, "slides": 0,
           "note": "macOS: fonts are not embedded automatically and line counts are not checked"}
    if not png_dir:
        return res
    was = subprocess.run(["pgrep", "-x", "Microsoft PowerPoint"], capture_output=True).returncode == 0
    with tempfile.TemporaryDirectory() as tmp:
        work = Path(tmp) / "deck.pptx"
        shutil.copyfile(src, work)
        outdir = Path(tmp) / "png"
        script = f'''
tell application "Microsoft PowerPoint"
  open POSIX file "{work}"
  set thePres to active presentation
  save thePres in (POSIX file "{outdir}") as save as PNG
  close thePres saving no
  if {str(not was).lower()} and (count of presentations) is 0 then quit
end tell'''
        try:
            p = subprocess.run(["osascript", "-e", script], capture_output=True, text=True, timeout=600)
        except subprocess.TimeoutExpired:
            return dict(res, ok=False, error="PowerPoint did not answer")
        if p.returncode != 0:
            return dict(res, ok=False, error=p.stderr.strip()[-300:])
        files = sorted(outdir.glob("*.png"), key=lambda f: int("".join(ch for ch in f.stem if ch.isdigit()) or 0))
        for i, f in enumerate(files, 1):
            shutil.copyfile(f, Path(png_dir) / f"slide-{i:02d}.png")
        res["slides"] = len(files)
    return res


_MARKS = set("\u0e31\u0e34\u0e35\u0e36\u0e37\u0e38\u0e39\u0e3a\u0e47\u0e48\u0e49\u0e4a\u0e4b\u0e4c\u0e4d\u25cf\u2022\u00a0\u000b\r\n\t ")


def _norm(t):
    return "".join(ch for ch in t if ch not in _MARKS)


def compare(checks, shapes, tol=3.0):
    """Chrome's line counts (checks, from the build) against PowerPoint's (shapes, from run()).
    Returns (problems, grew, overflow, matched, moved): problems is a list of report lines; moved
    counts frames with the same number of lines that break at another place."""
    by = {}
    for s in shapes or []:
        by[(s["slide"], s["name"], s.get("row") or 0, s.get("col") or 0)] = s
    out, grew, over, matched, moved = [], 0, 0, 0, 0
    for c in checks:
        s = by.get((c["slide"], c["name"], c.get("row", 0), c.get("col", 0)))
        if not s:
            continue
        matched += 1
        where = f"slide {c['slide']}  {c['name']}" + (f" r{c['row']}c{c['col']}" if c.get("row") else "")
        notes = []
        if s["lines"] > c["lines"] > 0:
            notes.append(f"{c['lines']} line(s) in Chrome, {s['lines']} in PowerPoint")
            grew += 1
        elif c.get("starts") and s.get("starts"):
            ppt = [_norm(t) for t in s["starts"]]
            miss = [t for t in c["starts"] if not any(p.startswith(_norm(t)[:4]) for p in ppt)]
            if miss:
                notes.append("same line count, but PowerPoint breaks elsewhere (Chrome starts a line at: "
                             + ", ".join(f'"{t}"' for t in miss[:3]) + "): look at it")
                moved += 1
        if c.get("kind") == "cell":
            room = (c.get("h") or s["rowh"]) - s["mt"] - s["mb"]
            if s["bh"] > room + tol:
                notes.append(f"text is {s['bh'] - room:.0f}pt taller than its row (overflow)")
                over += 1
        elif c["wrap"] == "none":
            room = s["w"] - 2                   # a label may use its padding, not leave its box
            if c.get("deco") and s["bw"] > room + tol:
                notes.append(f"text is {s['bw'] - room:.0f}pt wider than its box (overflow)")
                over += 1
        else:
            room = s["h"] - s["mt"] - s["mb"]
            if s["bh"] > room + tol:
                notes.append(f"text is {s['bh'] - room:.0f}pt taller than its box (overflow)")
                over += 1
        if notes:
            out.append(f"  {where}: " + "; ".join(notes))
    return out, grew, over, matched, moved
