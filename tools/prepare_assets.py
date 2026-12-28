"""Turn the raw brand assets into shippable ones.

The supplied file is RGB (no alpha), black ink on white, with wide margins. For the app it
needs: white knocked out to transparency, a tight crop, and a square icon variant that stays
legible on a dark Windows taskbar.

    python tools/prepare_assets.py
"""

from __future__ import annotations

import os

from PIL import Image, ImageDraw

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SOURCE = os.path.join(ROOT, "assets", "logo.png")
BACKGROUND = os.path.join(ROOT, "assets", "background.jpg")
OUT_DIR = os.path.join(ROOT, "src", "sijia_merge", "ui", "assets")
WHITE_CUTOFF = 235          # anything lighter than this becomes transparent
PAD_RATIO = 0.06


def knock_out_white(image: Image.Image) -> Image.Image:
    image = image.convert("RGBA")
    pixels = image.load()
    width, height = image.size
    for y in range(height):
        for x in range(width):
            r, g, b, _ = pixels[x, y]
            level = (r + g + b) / 3
            if level >= WHITE_CUTOFF:
                pixels[x, y] = (r, g, b, 0)
            elif level > 120:
                # Feather the anti-aliased edge instead of hard-clipping it.
                pixels[x, y] = (r, g, b, int(255 * (WHITE_CUTOFF - level) / (WHITE_CUTOFF - 120)))
    return image


def main() -> int:
    os.makedirs(OUT_DIR, exist_ok=True)
    mark = knock_out_white(Image.open(SOURCE))

    bbox = mark.getbbox()
    if bbox is None:
        raise SystemExit("logo appears to be blank")
    mark = mark.crop(bbox)
    mark.save(os.path.join(OUT_DIR, "logo.png"))
    print(f"  logo.png       {mark.size[0]}x{mark.size[1]}  (trimmed, alpha)")

    # Square icon: the mark centred on a white rounded tile, so it stays visible
    # on both light and dark Windows taskbars.
    side = max(mark.size)
    pad = int(side * PAD_RATIO * 2)
    canvas = Image.new("RGBA", (side + pad * 2, side + pad * 2), (255, 255, 255, 255))
    offset = ((canvas.size[0] - mark.size[0]) // 2, (canvas.size[1] - mark.size[1]) // 2)
    canvas.paste(mark, offset, mark)
    canvas.save(os.path.join(OUT_DIR, "icon.png"))
    print(f"  icon.png       {canvas.size[0]}x{canvas.size[1]}  (square, white tile)")

    # A white tick for the QCheckBox indicator. Qt stops painting the native indicator
    # once a stylesheet is applied, so the checked state needs a real image.
    tick = Image.new("RGBA", (48, 48), (0, 0, 0, 0))
    pen = ImageDraw.Draw(tick)
    pen.line([(11, 25), (20, 34), (37, 15)], fill=(255, 255, 255, 255), width=7, joint="curve")
    tick.resize((16, 16), Image.LANCZOS).save(os.path.join(OUT_DIR, "check.png"))
    print("  check.png      16x16  (checkbox tick)")

    if os.path.exists(BACKGROUND):
        art = Image.open(BACKGROUND).convert("RGB")
        art.save(os.path.join(OUT_DIR, "header.jpg"), quality=88, optimize=True)
        print(f"  header.jpg     {art.size[0]}x{art.size[1]}  (header artwork)")

    ico_path = os.path.join(ROOT, "build", "app.ico")
    os.makedirs(os.path.dirname(ico_path), exist_ok=True)
    canvas.save(ico_path, sizes=[(s, s) for s in (16, 24, 32, 48, 64, 128, 256)])
    print(f"  build/app.ico  multi-resolution")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
