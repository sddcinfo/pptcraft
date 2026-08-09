"""Hand-built one-slide PPTX for the critical-path proof.

Used by /api/deck/{id}/edit-slide while the OOXML pipeline (P3) is being
built out. Produces a single-slide presentation a taskpane can splice via
`context.presentation.insertSlidesFromBase64(...)`.
"""

from __future__ import annotations

import io

from pptx import Presentation
from pptx.util import Emu


def build_stub_one_slide_pptx(
    *, title: str, subtitle: str, slide_width_emu: int = 12_192_000, slide_height_emu: int = 6_858_000
) -> bytes:
    """Return PPTX bytes for a single title slide of the given canvas size."""
    prs = Presentation()
    prs.slide_width = Emu(slide_width_emu)
    prs.slide_height = Emu(slide_height_emu)

    title_layout = prs.slide_layouts[0]  # built-in: Title slide
    slide = prs.slides.add_slide(title_layout)
    if slide.shapes.title is not None:
        slide.shapes.title.text = title
    # The Title layout's second placeholder is the subtitle.
    if len(slide.placeholders) > 1:
        slide.placeholders[1].text = subtitle

    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue()
