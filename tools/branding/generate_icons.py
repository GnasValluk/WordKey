"""Generate the WordKey brand icon (ring + A + check badge) as ICO/PNG.

Design (see docs/UI_UX.md §2.1): rounded Word Blue document with a lighter folded
top-right corner, a white stylized "A", and a restrained green check badge.

Usage: python tools/branding/generate_icons.py
Outputs:
  assets/branding/wordkey.ico          multi-size icon (16..256)
  assets/branding/wordkey-256.png      preview / store metadata
  src/WordKey.App/Assets/wordkey.ico   application icon
  src/WordKey.App/Assets/logo-256.png  in-app header logo
"""
from __future__ import annotations

import shutil
from pathlib import Path

from PIL import Image, ImageDraw

ROOT = Path(__file__).resolve().parents[2]
BRAND_DIR = ROOT / "assets" / "branding"
APP_ASSETS = ROOT / "src" / "WordKey.App" / "Assets"

WORD_BLUE = (24, 90, 189, 255)       # #185ABD
FOLD_BLUE = (91, 143, 224, 255)      # lighter fold
WHITE = (255, 255, 255, 255)
GREEN = (16, 124, 16, 255)           # #107C10
ICO_SIZES = [16, 20, 24, 32, 48, 64, 128, 256]


def _line(draw: ImageDraw.ImageDraw, points: list[tuple[int, int]], width: int, fill) -> None:
    draw.line(points, fill=fill, width=width, joint="curve")
    radius = width // 2
    for x, y in points:
        draw.ellipse((x - radius, y - radius, x + radius, y + radius), fill=fill)


def render_master(scale: int = 4) -> Image.Image:
    s = 256 * scale
    img = Image.new("RGBA", (s, s), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)

    def p(*coords: float) -> list[tuple[int, int]]:
        return [(int(x * scale), int(y * scale)) for x, y in coords]

    # Document body (rounded) with a folded top-right corner.
    d.rounded_rectangle(
        tuple(int(v * scale) for v in (34, 20, 196, 236)),
        radius=24 * scale,
        fill=WORD_BLUE,
    )
    d.polygon(p((150, 20), (196, 66), (150, 66)), fill=FOLD_BLUE)
    d.rounded_rectangle(
        tuple(int(v * scale) for v in (34, 20, 196, 236)),
        radius=24 * scale,
        outline=WORD_BLUE,
        width=4 * scale,
    )

    # Stylized "A": two legs + crossbar, rounded caps.
    stroke = 20 * scale
    _line(d, p((112, 74), (72, 186)), stroke, WHITE)
    _line(d, p((112, 74), (152, 186)), stroke, WHITE)
    _line(d, p((87, 142), (137, 142)), 15 * scale, WHITE)

    # Check badge (bottom-right): green circle with white ring + white tick.
    cx, cy, r = 188, 190, 34
    d.ellipse(
        tuple(int(v * scale) for v in (cx - r, cy - r, cx + r, cy + r)),
        fill=GREEN,
        outline=WHITE,
        width=7 * scale,
    )
    _line(d, p((172, 190), (184, 203), (205, 176)), 10 * scale, WHITE)

    return img.resize((256, 256), Image.LANCZOS)


def main() -> None:
    BRAND_DIR.mkdir(parents=True, exist_ok=True)
    APP_ASSETS.mkdir(parents=True, exist_ok=True)

    master = render_master()
    png_path = BRAND_DIR / "wordkey-256.png"
    master.save(png_path)

    ico_path = BRAND_DIR / "wordkey.ico"
    master.save(ico_path, format="ICO", sizes=[(s, s) for s in ICO_SIZES])

    shutil.copy2(ico_path, APP_ASSETS / "wordkey.ico")
    shutil.copy2(png_path, APP_ASSETS / "logo-256.png")
    print(f"Wrote {ico_path} ({', '.join(str(s) for s in ICO_SIZES)} px)")
    print(f"Wrote {png_path}")
    print(f"Copied assets to {APP_ASSETS}")


if __name__ == "__main__":
    main()
