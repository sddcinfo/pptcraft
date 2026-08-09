"""Assemble a multi-slide .pptx from a DeckRow.

Strategy: re-render every slide's schema into one Presentation that opens
from the chosen theme template. Cleaner than zipping slide-N.pptx blobs
(those each carry their own theme/master parts; a naive merge produces a
deck with N copies of the master).
"""

from __future__ import annotations

import io
from collections.abc import Sequence

from ppt_craft.registry import DeckRow
from ppt_craft.render import _accents_for, _open_blank_from_theme, _theme_meta, render_slide_into
from ppt_craft.schema import ARCHIVE_DIVIDER_TITLE, Slide, new_slide_id


def assemble_deck_pptx(deck: DeckRow) -> bytes:
    """Render every SlideRow schema into one .pptx; return bytes.

    Archived slides (if the registry tracks any) land after a "// archived"
    divider so the never-delete promise materialises in the output deck.
    """
    return assemble_slides_pptx(
        deck.theme,
        [row.schema for row in deck.slides],
        archived=[row.schema for row in getattr(deck, "archived", [])],
    )


def assemble_slides_pptx(theme: str, slides: Sequence[Slide], *, archived: Sequence[Slide] = ()) -> bytes:
    """Render every `Slide` schema into one .pptx opened from `theme`; return bytes.

    Shared by the server's deck registry (`assemble_deck_pptx`) and the CLI
    `draft` path, which both need to flatten a list of single-slide schemas
    into one openable presentation. Delegates per-slide work to
    `render.render_slide_into` so layout/visual logic stays single-sourced.

    `archived` slides are appended after a "// archived" divider, honouring the
    never-delete archival promise.
    """
    if not slides and not archived:
        # Empty deck - give the caller something opening cleanly.
        return _empty_presentation(theme)

    prs = _open_blank_from_theme(theme)
    meta = _theme_meta(theme)
    accents = _accents_for(meta)

    for schema in slides:
        render_slide_into(prs, theme=theme, slide=schema, meta=meta, accents=accents)

    if archived:
        divider = Slide(id=new_slide_id(), layout="divider", title=ARCHIVE_DIVIDER_TITLE)
        render_slide_into(prs, theme=theme, slide=divider, meta=meta, accents=accents)
        for schema in archived:
            render_slide_into(prs, theme=theme, slide=schema, meta=meta, accents=accents)

    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue()


def _empty_presentation(theme: str) -> bytes:
    prs = _open_blank_from_theme(theme)
    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue()
