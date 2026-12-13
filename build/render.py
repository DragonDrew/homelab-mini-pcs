"""Renders build/table.html to homelab-mini-pcs.png with headless Chrome or Edge.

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

HERE = Path(__file__).resolve().parent
OUT = Path(sys.argv[1]) if len(sys.argv) > 1 else HERE.parent
HTML = HERE / "table.html"
WIDTH = 1540  # CSS pixels; matches the body width in build.py
SCALE = 2     # output is 2x for sharp text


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


def main():
    if not HTML.exists():
        sys.exit("build/table.html is missing. Run build/build.py first.")
    with tempfile.TemporaryDirectory() as tmp:
        shot = Path(tmp) / "shot.png"
        subprocess.run(
            [find_browser(), "--headless=new", "--disable-gpu", "--hide-scrollbars",
             f"--user-data-dir={tmp}", f"--force-device-scale-factor={SCALE}",
             f"--window-size={WIDTH},3000", f"--screenshot={shot}", HTML.as_uri()],
            check=True, capture_output=True,
        )
        img = Image.open(shot).convert("RGB")
        # Trim the empty space below the table, keeping a small margin.
        box = ImageChops.difference(img, Image.new("RGB", img.size, "white")).getbbox()
        img.crop((0, 0, img.width, box[3] + 32 * SCALE)).save(OUT / "homelab-mini-pcs.png")
    print(f"Wrote {OUT / 'homelab-mini-pcs.png'}")


if __name__ == "__main__":
    main()
