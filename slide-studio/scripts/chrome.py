"""Locate a Chrome/Chromium/Edge binary for headless rendering. Override with $CHROME.

Scripts use HEADLESS (binary + headless flags). On Linux (e.g. the claude.ai sandbox) it adds
--no-sandbox and friends, because containers run as root and have a small /dev/shm.
"""
import glob
import os
import shutil
import sys
from pathlib import Path

CANDIDATES = {
    "win32": [r"C:\Program Files\Google\Chrome\Application\chrome.exe",
              r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
              os.path.expandvars(r"%LOCALAPPDATA%\Google\Chrome\Application\chrome.exe"),
              r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"],
    "darwin": ["/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
               "/Applications/Chromium.app/Contents/MacOS/Chromium",
               "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge"],
}
NAMES = ("google-chrome", "google-chrome-stable", "chromium", "chromium-browser", "chrome", "msedge")
# Chromium downloaded by Playwright (pip install playwright && playwright install chromium)
PLAYWRIGHT_GLOBS = [
    os.path.expanduser("~/.cache/ms-playwright/chromium-*/chrome-linux*/chrome"),
    os.path.expanduser("~/Library/Caches/ms-playwright/chromium-*/chrome-mac*/Chromium.app/Contents/MacOS/Chromium"),
    os.path.expandvars(r"%LOCALAPPDATA%\ms-playwright\chromium-*\chrome-win*\chrome.exe"),
]


def locate():
    """Return the browser path, or None when nothing is found."""
    if os.environ.get("CHROME"):
        return os.environ["CHROME"]
    for p in CANDIDATES.get(sys.platform, []):
        if Path(p).exists():
            return p
    for name in NAMES:
        if shutil.which(name):
            return shutil.which(name)
    pw = os.environ.get("PLAYWRIGHT_BROWSERS_PATH")
    globs = ([os.path.join(pw, "chromium-*", "chrome-*", "chrome")] if pw else []) + PLAYWRIGHT_GLOBS
    for g in globs:
        hits = sorted(glob.glob(g))
        if hits:
            return hits[-1]
    return None


def find_chrome():
    p = locate()
    if not p:
        raise SystemExit("Chrome not found: set the CHROME environment variable to its path, "
                         "or run: pip install playwright && playwright install chromium")
    return p


def headless_cmd(chrome):
    extra = ["--no-sandbox", "--disable-dev-shm-usage", "--disable-gpu"] if sys.platform.startswith("linux") else []
    return [chrome, "--headless=new", *extra]


CHROME = find_chrome()
HEADLESS = headless_cmd(CHROME)
