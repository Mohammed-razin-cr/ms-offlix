"""Prepare application icons and the splash logo from the brand master.

Run from any directory with Python and Pillow installed.
"""
from base64 import b64encode
from io import BytesIO
from pathlib import Path
import re

from PIL import Image

ROOT = Path(__file__).resolve().parents[1]
MASTER = ROOT / "assets/branding/ms-offlix-logo.png"
DESKTOP = ROOT / "apps/desktop"
PUBLIC = ROOT / "apps/playground/public"

logo = Image.open(MASTER).convert("RGBA")

# The upper portion is the standalone emblem. Its wordmark is kept in the
# master and the About image, where it has enough room to remain readable.
emblem = logo.crop((224, 134, 1008, 930))
icon = Image.new("RGBA", (512, 512))
emblem.thumbnail((466, 466), Image.Resampling.LANCZOS)
icon.alpha_composite(emblem, ((512 - emblem.width) // 2, (512 - emblem.height) // 2))
icon.save(DESKTOP / "build/icon.png", optimize=True)
icon.save(DESKTOP / "build/icon.ico", sizes=[(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)])
icon.resize((128, 128), Image.Resampling.LANCZOS).save(PUBLIC / "offlix.png", optimize=True)

logo.thumbnail((384, 384), Image.Resampling.LANCZOS)
logo.save(PUBLIC / "offlix-logo.png", optimize=True)

splash_icon = BytesIO()
icon.resize((96, 96), Image.Resampling.LANCZOS).save(splash_icon, format="PNG", optimize=True)
splash = DESKTOP / "assets/classic-splash.html"
html = splash.read_text(encoding="utf-8")
encoded = b64encode(splash_icon.getvalue()).decode("ascii")
html, replacements = re.subn(r'data:image/png;base64,[^"]+', "data:image/png;base64," + encoded, html, count=1)
if replacements != 1:
    raise ValueError("The splash screen's logo was not found.")
splash.write_text(html, encoding="utf-8")
