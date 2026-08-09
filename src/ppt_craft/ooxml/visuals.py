"""Render the `icon_grid` and `diagram` visual kinds.

These are the two `Visual.kind`s the renderer historically deferred
(`render.py` "P3 follow-up"). Both draw native autoshapes (no images), so
they render offline without LibreOffice and recolour from the theme accents.
"""

from __future__ import annotations

from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Emu, Pt

from ppt_craft.schema import Diagram, IconGrid

_FALLBACK_ACCENT = "1F4E79"


def _accent(accents: list[str], i: int) -> RGBColor:
    raw = accents[i % len(accents)] if accents else _FALLBACK_ACCENT
    return RGBColor.from_string(raw.lstrip("#"))


def _fill(shape, color: RGBColor) -> None:
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()


def add_icon_grid(sld, grid: IconGrid, *, x_emu: int, y_emu: int, cx_emu: int, cy_emu: int, accents: list[str]) -> None:
    """Lay {icon, label} items into an N-column grid of accent cells."""
    items = grid.items
    if not items:
        return
    cols = min(len(items), 3) or 1
    rows = (len(items) + cols - 1) // cols
    cell_w = cx_emu // cols
    cell_h = cy_emu // rows
    pad = int(min(cell_w, cell_h) * 0.08)
    for i, item in enumerate(items):
        r, c = divmod(i, cols)
        bx = x_emu + c * cell_w + pad
        by = y_emu + r * cell_h + pad
        shape = sld.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, Emu(bx), Emu(by), Emu(cell_w - 2 * pad), Emu(cell_h - 2 * pad)
        )
        _fill(shape, _accent(accents, i))
        tf = shape.text_frame
        tf.word_wrap = True
        glyph = (item.get("icon") or "").strip()
        label = (item.get("label") or "").strip()
        tf.text = f"{glyph}\n{label}".strip() if glyph else label
        tf.paragraphs[0].font.size = Pt(20)
        for para in tf.paragraphs:
            para.alignment = PP_ALIGN.CENTER


def add_diagram(sld, diagram: Diagram, *, x_emu: int, y_emu: int, cx_emu: int, cy_emu: int, accents: list[str]) -> None:
    """Draw an ordered left-to-right process flow: boxes joined by arrows."""
    steps = diagram.steps
    if not steps:
        return
    n = len(steps)
    gap = int(cx_emu * 0.04) if n > 1 else 0
    box_w = (cx_emu - gap * (n - 1)) // n
    box_h = min(cy_emu, int(box_w * 0.7))
    by = y_emu + (cy_emu - box_h) // 2
    for i, step in enumerate(steps):
        bx = x_emu + i * (box_w + gap)
        box = sld.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Emu(bx), Emu(by), Emu(box_w), Emu(box_h))
        _fill(box, _accent(accents, i))
        tf = box.text_frame
        tf.word_wrap = True
        tf.text = step
        for para in tf.paragraphs:
            para.alignment = PP_ALIGN.CENTER
        if i < n - 1 and gap > 0:
            ax = bx + box_w
            arrow = sld.shapes.add_shape(
                MSO_SHAPE.RIGHT_ARROW, Emu(ax), Emu(by + box_h // 3), Emu(gap), Emu(box_h // 3)
            )
            _fill(arrow, _accent(accents, i))
