"""Draws packaging/windows/oyu.ico from the site's mark (site/favicon.svg): a mint rounded square with three bars.

Run once after changing the mark: python packaging/windows/make_icon.py (needs Pillow)."""

from pathlib import Path

from PIL import Image, ImageDraw

S = 1024  # draw big, let Pillow scale down to each icon size
img = Image.new("RGBA", (S, S), (0, 0, 0, 0))
d = ImageDraw.Draw(img)
u = S / 32  # the SVG is 32 x 32
d.rounded_rectangle([0, 0, S - 1, S - 1], radius=int(8 * u), fill="#63e6be")
for y in (9, 14.75, 20.5):
    d.rectangle([8 * u, y * u, 24 * u, (y + 2.5) * u], fill="#1c1917")
out = Path(__file__).with_name("oyu.ico")
img.save(out, sizes=[(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)])
print(f"wrote {out}")
