"""Layout-aware placement + new visual kinds + archival assembly (no LLM)."""

from __future__ import annotations

import io

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

from ppt_craft.assemble import assemble_slides_pptx
from ppt_craft.render import render_one_slide_pptx
from ppt_craft.schema import (
    ARCHIVE_DIVIDER_TITLE,
    Diagram,
    IconGrid,
    Paragraph,
    Run,
    Slide,
    Visual,
)


def _open(pptx_bytes: bytes) -> Presentation:
    return Presentation(io.BytesIO(pptx_bytes))


def _ph_text(slide, idx: int) -> str | None:
    for ph in slide.placeholders:
        if ph.placeholder_format.idx == idx:
            return ph.text_frame.text
    return None


def _autoshapes(slide):
    return [s for s in slide.shapes if s.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE]


def _para(text: str) -> Paragraph:
    return Paragraph(runs=[Run(text=text)], bullet=True)


# ── two_column ────────────────────────────────────────────────────────


def test_two_column_body_columns_fill_both_placeholders():
    slide = Slide(
        id="s1",
        layout="two_column",
        title="Risks vs. mitigations",
        body_columns=[[_para("Cold-load adds 3 min")], [_para("Warm pool keeps it resident")]],
    )
    prs = _open(render_one_slide_pptx(theme="corporate", slide=slide))
    sld = prs.slides[0]
    assert "Cold-load" in (_ph_text(sld, 1) or "")
    assert "Warm pool" in (_ph_text(sld, 2) or "")


def test_two_column_falls_back_to_splitting_flat_body():
    slide = Slide(
        id="s1",
        layout="two_column",
        title="Split",
        body=[_para("alpha"), _para("beta"), _para("gamma"), _para("delta")],
    )
    prs = _open(render_one_slide_pptx(theme="corporate", slide=slide))
    sld = prs.slides[0]
    left = _ph_text(sld, 1) or ""
    right = _ph_text(sld, 2) or ""
    assert "alpha" in left and "gamma" in right  # halved across the two columns


# ── image_text caption ────────────────────────────────────────────────


def test_image_text_routes_body_to_caption_placeholder():
    slide = Slide(
        id="s1",
        layout="image_text",
        title="Captioned",
        body=[_para("A short caption beside the picture")],
    )
    prs = _open(render_one_slide_pptx(theme="minimal", slide=slide))
    sld = prs.slides[0]
    caption = _ph_text(sld, 2) or _ph_text(sld, 1) or ""
    assert "short caption" in caption


# ── icon_grid + diagram ───────────────────────────────────────────────


def test_icon_grid_draws_one_cell_per_item():
    slide = Slide(
        id="s1",
        layout="title_content",
        title="What ships",
        visual=Visual(
            kind="icon_grid",
            icon_grid=IconGrid(items=[{"icon": str(i), "label": f"item {i}"} for i in range(4)]),
        ),
    )
    prs = _open(render_one_slide_pptx(theme="dark-tech", slide=slide))
    shapes = _autoshapes(prs.slides[0])
    assert len(shapes) == 4
    assert any("item 0" in s.text_frame.text for s in shapes)


def test_diagram_draws_boxes_and_connecting_arrows():
    slide = Slide(
        id="s1",
        layout="title_content",
        title="Pipeline",
        visual=Visual(kind="diagram", diagram=Diagram(steps=["Plan", "Build", "Ship"])),
    )
    prs = _open(render_one_slide_pptx(theme="corporate", slide=slide))
    shapes = _autoshapes(prs.slides[0])
    # 3 step boxes + 2 arrows between them.
    assert len(shapes) == 5
    assert any(s.text_frame.text == "Build" for s in shapes)


# ── divider styling ───────────────────────────────────────────────────


def test_divider_centres_title_and_adds_accent_bar():
    slide = Slide(id="s1", layout="divider", title="Section two")
    prs = _open(render_one_slide_pptx(theme="corporate", slide=slide))
    sld = prs.slides[0]
    # The accent bar is an autoshape added on top of the title-only master.
    assert len(_autoshapes(sld)) >= 1


# ── archival assembly ─────────────────────────────────────────────────


def test_archived_slides_land_after_a_divider():
    live = Slide(id="s1", layout="title", title="Cover")
    archived = Slide(id="s2", layout="title_content", title="Old idea")
    prs = _open(assemble_slides_pptx("corporate", [live], archived=[archived]))
    titles = [s.shapes.title.text if s.shapes.title else "" for s in prs.slides]
    assert titles[0] == "Cover"
    assert ARCHIVE_DIVIDER_TITLE in titles
    assert titles[-1] == "Old idea"
    # divider sits between live and archived content.
    assert titles.index(ARCHIVE_DIVIDER_TITLE) < titles.index("Old idea")
