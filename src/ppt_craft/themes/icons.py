"""Generate the 16/32/80 PNG icons referenced by the OfficeApp manifest.

Simple "C" glyph in the chosen accent colour, baked at install time.
Idempotent: existing files at the right size are left alone unless
`force=True`. Lives under the taskpane static dir so the same files
serve directly from `https://host:port/icon-NN.png`.
"""

from __future__ import annotations

from pathlib import Path

from PIL import Image, ImageDraw, ImageFont

TASKPANE_STATIC = Path(__file__).parent.parent / "static" / "taskpane"
SIZES = (16, 32, 80)
ACCENT = "#C4763A"  # warm rust - taskpane chrome accent
FG = "#FFFFFF"


def _draw_icon(size: int, accent: str = ACCENT, fg: str = FG) -> Image.Image:
    img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    draw = ImageDraw.Draw(img)
    # Filled rounded square
    radius = max(2, size // 6)
    draw.rounded_rectangle((0, 0, size - 1, size - 1), radius=radius, fill=accent)
    # "C" glyph - let Pillow fall back to the default bitmap font; sizing
    # via font.size differs across Pillow versions, so we render and centre.
    try:
        font = ImageFont.truetype("DejaVuSans-Bold.ttf", int(size * 0.7))
    except OSError:
        font = ImageFont.load_default()
    text = "C"
    bbox = draw.textbbox((0, 0), text, font=font)
    tw = bbox[2] - bbox[0]
    th = bbox[3] - bbox[1]
    draw.text(((size - tw) / 2 - bbox[0], (size - th) / 2 - bbox[1]), text, fill=fg, font=font)
    return img


def build_icons(*, force: bool = False, out_dir: Path = TASKPANE_STATIC) -> list[Path]:
    """Generate icon-{16,32,80}.png; return their paths."""
    out_dir.mkdir(parents=True, exist_ok=True)
    out: list[Path] = []
    for size in SIZES:
        path = out_dir / f"icon-{size}.png"
        if path.exists() and not force:
            out.append(path)
            continue
        img = _draw_icon(size)
        img.save(path, format="PNG")
        out.append(path)
    return out
