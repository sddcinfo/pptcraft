"""Materialise a `Slide` JSON spec into a one-slide `.pptx` (BytesIO bytes).

The output is exactly what the Office.js taskpane consumes via
`context.presentation.insertSlidesFromBase64(b64, options)` - a tiny
PowerPoint package containing a single slide drawn from the chosen
theme template's masters.

Visuals (charts/tables) go through python-pptx so the embedded workbook
+ `c:externalData` link land correctly (Edit Data parity).
"""

from __future__ import annotations

import io
import json
from pathlib import Path

from pptx import Presentation as PptxPresentation
from pptx.util import Emu

from ppt_craft.ooxml import layouts, visuals
from ppt_craft.ooxml.charts import add_chart_to_slide
from ppt_craft.schema import Slide, TableSpec
from ppt_craft.themes import theme_meta_path, theme_path

P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"


def _theme_meta(theme: str) -> dict:
    meta_path = theme_meta_path(theme)
    if not meta_path.exists():
        raise FileNotFoundError(f"theme metadata missing: {meta_path}. Run `ppt-craft themes build`.")
    return json.loads(meta_path.read_text())


def _open_blank_from_theme(theme: str) -> PptxPresentation:
    """Open the theme template and remove every existing slide.

    The masters/layouts/theme parts stay; we add one fresh slide on top.
    """
    pptx_path = theme_path(theme)
    if not pptx_path.exists():
        raise FileNotFoundError(f"theme template missing: {pptx_path}. Run `ppt-craft themes build`.")
    prs = PptxPresentation(pptx_path)
    # Remove all existing slides - python-pptx doesn't expose Slide.delete()
    # cleanly, so drop them by their relationship + sldIdLst entry.
    sldIdLst = prs.slides._sldIdLst
    for sld_id in list(sldIdLst):
        rId = sld_id.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
        if rId:
            prs.part.drop_rel(rId)
        sldIdLst.remove(sld_id)
    return prs


def _set_title(slide, title: str) -> None:
    if slide.shapes.title is not None:
        slide.shapes.title.text = title


def _add_table(slide, spec: TableSpec, *, x_emu: int, y_emu: int, cx_emu: int, cy_emu: int) -> None:
    n_rows = 1 + len(spec.rows)
    n_cols = max(1, len(spec.headers))
    table_shape = slide.shapes.add_table(n_rows, n_cols, Emu(x_emu), Emu(y_emu), Emu(cx_emu), Emu(cy_emu))
    tbl = table_shape.table
    for c, header in enumerate(spec.headers):
        tbl.cell(0, c).text = header
    for r, row in enumerate(spec.rows, start=1):
        for c, cell in enumerate(row):
            if c < n_cols:
                tbl.cell(r, c).text = cell


def _layout_index_for(theme: str, layout_name: str) -> int:
    meta = _theme_meta(theme)
    layout_index = meta.get("layout_index", {})
    return layout_index.get(layout_name, 1)  # default Title and Content


def render_slide_into(prs: PptxPresentation, *, theme: str, slide: Slide, meta: dict, accents: list[str]) -> None:
    """Add one slide for `slide` into an already-open `prs` and fill it.

    Shared by `render_one_slide_pptx` (single slide) and
    `assemble.assemble_slides_pptx` (multi-slide deck) so all layout/visual
    placement logic lives in one place. `meta` and `accents` are the theme
    metadata + accent palette, computed once by the caller.
    """
    layout_idx = _layout_index_for(theme, slide.layout)
    layout = prs.slide_layouts[min(layout_idx, len(prs.slide_layouts) - 1)]
    sld = prs.slides.add_slide(layout)

    _set_title(sld, slide.title)
    # Layout-aware body placement (two_column splits across both content
    # placeholders, image_text uses the caption box, divider/closing skip body).
    layouts.apply_body(sld, slide)
    layouts.style_title(sld, slide, slide_width_emu=prs.slide_width, accents=accents)

    # Visual.
    if slide.visual is not None:
        sw = prs.slide_width
        sh = prs.slide_height
        # Default visual bbox: bottom 60% of canvas, with margin.
        margin = int(sw * 0.07)
        vis_x = margin
        vis_y = int(sh * 0.32)
        vis_cx = sw - 2 * margin
        vis_cy = sh - vis_y - margin
        palette = list(meta.get("palette", {}).values())

        if slide.visual.kind == "chart" and slide.visual.chart is not None:
            # accent slots are most contrast-friendly for series; pick those.
            add_chart_to_slide(
                sld,
                spec=slide.visual.chart,
                x_emu=vis_x,
                y_emu=vis_y,
                cx_emu=vis_cx,
                cy_emu=vis_cy,
                palette=accents or palette,
            )
        elif slide.visual.kind == "table" and slide.visual.table is not None:
            _add_table(sld, slide.visual.table, x_emu=vis_x, y_emu=vis_y, cx_emu=vis_cx, cy_emu=vis_cy)
        elif slide.visual.kind == "image" and slide.visual.image_path:
            _place_image(sld, slide, vis_x, vis_y, vis_cx, vis_cy)
        elif slide.visual.kind == "icon_grid" and slide.visual.icon_grid is not None:
            visuals.add_icon_grid(
                sld, slide.visual.icon_grid, x_emu=vis_x, y_emu=vis_y, cx_emu=vis_cx, cy_emu=vis_cy, accents=accents
            )
        elif slide.visual.kind == "diagram" and slide.visual.diagram is not None:
            visuals.add_diagram(
                sld, slide.visual.diagram, x_emu=vis_x, y_emu=vis_y, cx_emu=vis_cx, cy_emu=vis_cy, accents=accents
            )

    # Speaker notes.
    if slide.speaker_notes:
        sld.notes_slide.notes_text_frame.text = slide.speaker_notes


def _place_image(sld, slide: Slide, x: int, y: int, cx: int, cy: int) -> None:
    """Place an image. For `image_text`, drop it into the picture placeholder;
    otherwise add it at the default visual bbox."""
    img_path = Path(slide.visual.image_path)
    if not img_path.exists():
        return
    if slide.layout == "image_text":
        ph = layouts._placeholder(sld, 1)
        if ph is not None and hasattr(ph, "insert_picture"):
            try:
                ph.insert_picture(str(img_path))
                return
            except ValueError, KeyError:
                pass  # fall back to free placement
    sld.shapes.add_picture(str(img_path), Emu(x), Emu(y), Emu(cx), Emu(cy))


def _accents_for(meta: dict) -> list[str]:
    """Accent palette slots from theme meta (most contrast-friendly for series)."""
    return [v for k, v in meta.get("palette", {}).items() if k.startswith("accent")]


def render_one_slide_pptx(*, theme: str, slide: Slide) -> bytes:
    """Build a single-slide `.pptx` for `slide` against `theme`. Returns bytes."""
    prs = _open_blank_from_theme(theme)
    meta = _theme_meta(theme)
    render_slide_into(prs, theme=theme, slide=slide, meta=meta, accents=_accents_for(meta))

    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue()
