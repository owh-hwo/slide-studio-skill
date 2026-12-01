"""Report what this machine can do for slide-studio, and which workflow path to take.

    python env_check.py            # report only
    python env_check.py --install  # also try: pip install missing packages, playwright Chromium

Run it first in a sandbox you do not know (claude.ai, the API code tool, a fresh container).
Exit code 0 = full workflow, 1 = build works but some checks/exports are missing.
PowerPoint is reported too but is optional: it embeds fonts in the native PPTX and runs check_pptx.
"""
import importlib
import shutil
import subprocess
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
PACKAGES = {"pptx": "python-pptx", "PIL": "Pillow", "pypdf": "pypdf", "pypdfium2": "pypdfium2"}
NEEDS = {  # script -> what it needs besides Python
    "new_deck / make_theme / dg / diagrams.py": [],
    "check_overflow / check_linebreaks": ["chrome"],
    "render_slides (PNG + PDF)": ["chrome", "pypdf"],
    "contact_sheet": ["PIL"],
    "build_pptx (native PPTX, or --picture)": ["chrome", "pptx", "PIL"],
    "preview_theme": ["chrome", "PIL", "pypdf"],
}


def have_module(name):
    try:
        importlib.import_module(name)
        return True
    except Exception:
        return False


def find_browser():
    sys.path.insert(0, str(HERE))
    sys.modules.pop("chrome", None)
    try:
        import chrome
        return chrome.CHROME
    except SystemExit:
        return None


def browser_works(path):
    """Headless dump of a tiny page; proves the binary starts in this sandbox."""
    sys.path.insert(0, str(HERE))
    from chrome import headless_cmd
    try:
        r = subprocess.run([*headless_cmd(path), "--dump-dom", "data:text/html,<p>ok</p>"],
                           capture_output=True, text=True, timeout=60)
        return "<p>ok</p>" in r.stdout, (r.stderr or "").strip().splitlines()[-1:] or [""]
    except Exception as e:  # noqa: BLE001
        return False, [str(e)]


def pip(*args):
    r = subprocess.run([sys.executable, "-m", "pip", "install", "-q", *args], capture_output=True, text=True)
    return r.returncode == 0, (r.stderr or "").strip().splitlines()[-1:] or [""]


def main():
    install = "--install" in sys.argv
    print(f"python {sys.version.split()[0]} on {sys.platform}")

    missing = [p for m, p in PACKAGES.items() if not have_module(m)]
    if missing and install:
        ok, err = pip(*missing)
        print(f"pip install {' '.join(missing)}: {'ok' if ok else 'FAILED ' + err[0]}")
        missing = [p for m, p in PACKAGES.items() if not have_module(m)]

    chrome = find_browser()
    if not chrome and install:
        ok, err = pip("playwright")
        if ok:
            r = subprocess.run([sys.executable, "-m", "playwright", "install", "chromium"], capture_output=True, text=True)
            ok = r.returncode == 0
            err = (r.stderr or "").strip().splitlines()[-1:] or [""]
        print(f"playwright chromium: {'ok' if ok else 'FAILED ' + err[0]}")
        chrome = find_browser()
    works = False
    if chrome:
        works, err = browser_works(chrome)
        print(f"browser  {chrome}: {'starts' if works else 'does NOT start: ' + err[0]}")
    else:
        print("browser  not found")
    for m, p in PACKAGES.items():
        print(f"package  {p}: {'ok' if p not in missing else 'missing'}")

    avail = {"chrome": works, **{m: PACKAGES[m] not in missing for m in PACKAGES}}
    print("\nscripts:")
    full = True
    for script, needs in NEEDS.items():
        gaps = [n for n in needs if not avail[n]]
        full &= not gaps
        print(f"  {'ok     ' if not gaps else 'blocked'}  {script}" + (f"  (needs {', '.join(gaps)})" if gaps else ""))
    # PowerPoint is optional: without it the native PPTX is still built, only not embedded or checked
    try:
        import ppt_app
        ppt = ppt_app.available()
    except Exception:  # noqa: BLE001
        ppt = False
    if ppt and sys.platform == "win32":
        print("  ok       PowerPoint steps: embed fonts in the PPTX, check_pptx (line counts + slide PNGs)")
    elif ppt:
        print("  partly   PowerPoint steps: slide PNGs only on macOS; embed fonts by hand (Settings > Save)")
    else:
        print("  skipped  PowerPoint steps (no PowerPoint here): the PPTX is built without embedded fonts and "
              "check_pptx is skipped; this does not make the workflow REDUCED")
    print("\nworkflow:", "FULL: follow SKILL.md as written" if full else
          "REDUCED: see 'No browser or packages' in SKILL.md"
          + ("" if install else "; try again with --install first"))
    if not shutil.which("pip") and not have_module("pip"):
        print("note: pip is not available")
    return 0 if full else 1


if __name__ == "__main__":
    sys.exit(main())
