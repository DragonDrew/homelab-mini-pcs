"""Renders build/table-dark.html to homelab-mini-pcs.png (the default, dark) and
build/table.html to homelab-mini-pcs-light.png with headless Chrome or Edge.

Usage: python build/render.py [output folder]   (default: repo root)
Set BROWSER to the browser's path if it is not found automatically.
"""
import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

from PIL import Image, ImageChops

from page import WIDTH

HERE = Path(__file__).resolve().parent
OUT = Path(sys.argv[1]) if len(sys.argv) > 1 else HERE.parent
PAGES = [("table-dark.html", "homelab-mini-pcs.png"), ("table.html", "homelab-mini-pcs-light.png")]
SCALE = 1.5   # output pixels per CSS pixel, for sharp text
HEIGHT = 6000 # CSS pixels; must be taller than the page, the rest is trimmed
MARGIN = 44   # CSS pixels below the last line; matches the page padding


def find_browser():
    if os.environ.get("BROWSER"):
        return os.environ["BROWSER"]
    for name in ("google-chrome", "chromium", "chromium-browser", "chrome", "msedge"):
        path = shutil.which(name)
        if path:
            return path
    for path in (
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
    ):
        if os.path.exists(path):
            return path
    sys.exit("No Chrome or Edge found. Set BROWSER to its path.")


def render(browser, html, png):
    with tempfile.TemporaryDirectory() as tmp:
        shot = Path(tmp) / "shot.png"
        subprocess.run(
            [browser, "--headless=new", "--disable-gpu", "--hide-scrollbars",
             f"--user-data-dir={tmp}", f"--force-device-scale-factor={SCALE}",
             f"--window-size={WIDTH},{HEIGHT}", f"--screenshot={shot}", html.as_uri()],
            check=True, capture_output=True,
        )
        img = Image.open(shot).convert("RGB")
        # Trim the empty space below the page, keeping a small margin.
        # The top-left pixel is the page background, light or dark.
        bg = Image.new("RGB", img.size, img.getpixel((0, 0)))
        box = ImageChops.difference(img, bg).getbbox()
        if box[3] == img.height:
            sys.exit(f"{html.name} is taller than HEIGHT in render.py. Raise it.")
        img.crop((0, 0, img.width, box[3] + round(MARGIN * SCALE))).save(png)
    print(f"Wrote {png}")


def main():
    missing = [h for h, _ in PAGES if not (HERE / h).exists()]
    if missing:
        sys.exit(f"build/{missing[0]} is missing. Run build/build.py first.")
    browser = find_browser()
    for html, png in PAGES:
        render(browser, HERE / html, OUT / png)


if __name__ == "__main__":
    main()
