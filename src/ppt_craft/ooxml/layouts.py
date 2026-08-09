"""Layout-aware body placement + title styling, keyed off `Slide.layout`.

`render.render_slide_into` delegates body placement here so each layout fills
its master's placeholders the way that master intends:

- `two_column` (Two Content master, layout idx 3): split across content
  placeholders idx 1 and 2 - from `slide.body_columns` when present, else the
  flat `slide.body` halved.
- `image_text` (Picture with Caption master, idx 8): body text lands in the
  caption placeholder (idx 2), the picture in the picture placeholder (handled
  by the visual dispatch).
- `divider` / `closing`: title-only; centre the title and drop the body box.
- everything else: body in the primary content placeholder (idx 1).
"""

from __future__ import annotations

from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN

from ppt_craft.ooxml import slide_edit
from ppt_craft.schema import Paragraph, Slide

TITLE_ONLY_LAYOUTS = ("divider", "closing")


def _placeholder(sld, idx: int):
    """Return the placeholder with PowerPoint placeholder idx, or None."""
    try:
        return sld.placeholders[idx]
    except KeyError:
        return None


def _fill_placeholder(sld, idx: int, paragraphs: list[Paragraph]) -> None:
    if not paragraphs:
        return
    ph = _placeholder(sld, idx)
    if ph is None:
        return
    slide_edit.apply_paragraphs(ph._element, paragraphs)


def _split_body(body: list[Paragraph]) -> list[list[Paragraph]]:
    mid = (len(body) + 1) // 2
    return [body[:mid], body[mid:]]


def apply_body(sld, slide: Slide) -> None:
    """Place body content into the right placeholder(s) for `slide.layout`."""
    layout = slide.layout
    if layout in TITLE_ONLY_LAYOUTS:
        return  # title-only; no body box

    if layout == "two_column":
        cols = slide.body_columns or _split_body(slide.body)
        left = cols[0] if len(cols) > 0 else []
        right = cols[1] if len(cols) > 1 else []
        _fill_placeholder(sld, 1, left)
        _fill_placeholder(sld, 2, right)
        return

    if layout == "image_text":
        # Caption text goes in the body/caption placeholder (idx 2); the
        # picture is placed by the visual dispatch. Fall back to idx 1 if the
        # master has no separate caption placeholder.
        if slide.body:
            ph = _placeholder(sld, 2) or _placeholder(sld, 1)
            if ph is not None:
                slide_edit.apply_paragraphs(ph._element, slide.body)
        return

    # title / title_content / chart / table: primary content placeholder.
    _fill_placeholder(sld, 1, slide.body)


def style_title(sld, slide: Slide, *, slide_width_emu: int, accents: list[str]) -> None:
    """Centre the title + add an accent rule for divider/closing slides."""
    if slide.layout not in TITLE_ONLY_LAYOUTS:
        return
    title = sld.shapes.title
    if title is None:
        return
    for para in title.text_frame.paragraphs:
        para.alignment = PP_ALIGN.CENTER

    # A thin accent bar centred under the title.
    accent = accents[0] if accents else "1F4E79"
    cx = slide_width_emu
    bar_w = int(cx * 0.18)
    bar_h = max(1, int(cx * 0.006))
    bar_x = (cx - bar_w) // 2
    title_bottom = (title.top or 0) + (title.height or 0)
    bar_y = int(title_bottom + (title.height or 0) * 0.15) if title.height else int(cx * 0.4)
    bar = sld.shapes.add_shape(MSO_SHAPE.RECTANGLE, bar_x, bar_y, bar_w, bar_h)
    bar.fill.solid()
    bar.fill.fore_color.rgb = RGBColor.from_string(accent.lstrip("#"))
    bar.line.fill.background()
