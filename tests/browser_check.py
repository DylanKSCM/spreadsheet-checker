#!/usr/bin/env python3
"""Optional: open the demo pages in Chrome at two sizes and in both themes. Needs Playwright and Chrome.

    python tests/browser_check.py [--shots FOLDER]
"""
import argparse
import sys
from pathlib import Path

from playwright.sync_api import sync_playwright

OUT = Path(__file__).resolve().parent.parent / "output"

ap = argparse.ArgumentParser()
ap.add_argument("--shots", type=Path)
shots = ap.parse_args().shots
pages = sorted(OUT.glob("*.report.html"))
if not pages:
    sys.exit("Run python run.py first.")
bad = []
with sync_playwright() as pw:
    browser = pw.chromium.launch(channel="chrome")
    for path in pages:
        for width, height in ((1280, 860), (390, 844)):
            for theme in ("light", "dark"):
                page = browser.new_page(viewport={"width": width, "height": height}, color_scheme=theme)
                problems = []
                page.on("pageerror", lambda e: problems.append(str(e)))
                page.on("console", lambda m: problems.append(m.text) if m.type == "error" else None)
                page.on("request", lambda r: problems.append(r.url) if not r.url.startswith(("file:", "data:")) else None)
                page.goto(path.as_uri())
                page.wait_for_timeout(1800)
                if shots:
                    page.screenshot(path=shots / f"{path.stem}-{width}-{theme}.png")
                    page.screenshot(path=shots / f"{path.stem}-{width}-{theme}-full.png", full_page=True)
                page.evaluate("document.querySelectorAll('details').forEach(d => d.open = true)")
                if page.evaluate("document.documentElement.scrollWidth > innerWidth"):
                    problems.append("the page scrolls sideways")
                page.click("#theme")
                if page.evaluate("document.documentElement.dataset.theme") == theme:
                    problems.append("the theme button does nothing")
                page.close()
                print("PASS" if not problems else "FAIL", path.stem, width, theme, *problems)
                bad += problems
    browser.close()
sys.exit(1 if bad else 0)
