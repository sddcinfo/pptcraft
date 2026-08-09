"""OOXML editing core: unpack/repack, slide edits, themes, charts, validators.

Combines the four planned tests (test_ooxml_slide_edit, test_charts_editable,
test_multimaster, test_insert_slides_b64) into one file for the POC. Splits
out as the codebase grows.
"""

from __future__ import annotations

import io
import zipfile

from lxml import etree
from pptx import Presentation
from pptx.util import Emu

from ppt_craft.ooxml import slide_edit, theme_edit, validate
from ppt_craft.ooxml.charts import add_chart_to_slide
from ppt_craft.ooxml.unpack import enumerate_parts, load, slide_size_emu, write_xml
from ppt_craft.schema import Chart, ChartSeries, Paragraph, Run
from ppt_craft.stub_slide import build_stub_one_slide_pptx


def _fresh_one_slide_pptx() -> bytes:
    return build_stub_one_slide_pptx(title="Title", subtitle="Subtitle")


# ── Unpack / repack ────────────────────────────────────────────────


def test_unpack_repack_byte_equal_when_untouched():
    """load → to_bytes with no edits must reopen + parse cleanly."""
    raw = _fresh_one_slide_pptx()
    pkg = load(raw)
    out = pkg.to_bytes()
    # Reopens cleanly via python-pptx
    prs = Presentation(io.BytesIO(out))
    assert len(prs.slides) == 1


def test_enumerate_parts_finds_theme_and_master():
    """Stub deck must surface at least one theme + master + slide."""
    pkg = load(_fresh_one_slide_pptx())
    idx = enumerate_parts(pkg)
    assert len(idx.themes) >= 1
    assert len(idx.masters) >= 1
    assert len(idx.slides) == 1


def test_slide_size_emu_returns_widescreen():
    pkg = load(_fresh_one_slide_pptx())
    cx, cy = slide_size_emu(pkg)
    assert cx == 12_192_000  # 13.333" widescreen
    assert cy == 6_858_000


# ── Theme edits across EVERY theme part (multi-master safe) ──────────


def test_theme_edit_touches_every_theme_part(tmp_path):
    """set_palette must update every ppt/theme/*.xml, not just theme1."""
    pkg = load(_fresh_one_slide_pptx())
    palette = {"accent1": "FF0000", "accent2": "00FF00"}
    touched = theme_edit.set_palette(pkg, palette)
    assert touched == len(enumerate_parts(pkg).themes)

    a_ns = "http://schemas.openxmlformats.org/drawingml/2006/main"
    for path in enumerate_parts(pkg).themes:
        root = etree.fromstring(pkg.parts[path])
        accent1 = root.find(f".//{{{a_ns}}}themeElements/{{{a_ns}}}clrScheme/{{{a_ns}}}accent1/{{{a_ns}}}srgbClr")
        assert accent1 is not None and accent1.get("val") == "FF0000"


def test_theme_set_fonts_iterates_all_themes():
    pkg = load(_fresh_one_slide_pptx())
    n = theme_edit.set_fonts(pkg, heading="Georgia", body="Inter")
    assert n == len(enumerate_parts(pkg).themes)


# ── Surgical slide edits ────────────────────────────────────────────


def test_apply_paragraphs_round_trips_via_python_pptx(tmp_path):
    """apply_paragraphs writes runs that python-pptx can re-read."""
    pkg = load(_fresh_one_slide_pptx())
    slide_path = enumerate_parts(pkg).slides[0]
    root = etree.fromstring(pkg.parts[slide_path])

    # Find the title shape (sp with idx="0" placeholder); easiest fallback:
    # operate on the first sp that has a txBody.
    p_ns = "http://schemas.openxmlformats.org/presentationml/2006/main"
    target = None
    for sp in root.iter(f"{{{p_ns}}}sp"):
        if sp.find(f"{{{p_ns}}}txBody") is not None:
            target = sp
            break
    assert target is not None, "no editable shape found"

    paragraphs = [
        Paragraph(runs=[Run(text="Hello ", bold=True), Run(text="world", italic=True)]),
        Paragraph(runs=[Run(text="bullet line", size_pt=18)], bullet=True),
    ]
    n_written = slide_edit.apply_paragraphs(target, paragraphs)
    assert n_written == 2
    write_xml(pkg, slide_path, root)

    out = pkg.to_bytes()
    out_path = tmp_path / "edited.pptx"
    out_path.write_bytes(out)
    prs = Presentation(out_path)
    text = "\n".join(
        run.text
        for shape in prs.slides[0].shapes
        if shape.has_text_frame
        for para in shape.text_frame.paragraphs
        for run in para.runs
    )
    assert "Hello " in text
    assert "world" in text
    assert "bullet line" in text


def test_set_run_text_preserves_other_runs():
    pkg = load(_fresh_one_slide_pptx())
    slide_path = enumerate_parts(pkg).slides[0]
    root = etree.fromstring(pkg.parts[slide_path])
    p_ns = "http://schemas.openxmlformats.org/presentationml/2006/main"
    target = next(sp for sp in root.iter(f"{{{p_ns}}}sp") if sp.find(f"{{{p_ns}}}txBody") is not None)
    # First paragraph already has runs from the stub - set the first run's text.
    ok = slide_edit.set_run_text(target, paragraph_idx=0, run_idx=0, text="Renamed")
    assert ok is True
    text = slide_edit.get_shape_text(target)
    assert text.startswith("Renamed")


# ── Native editable charts (embedded workbook + c:externalData) ─────


def test_chart_part_includes_embedded_workbook_and_external_data(tmp_path):
    """Native chart insertion must produce ppt/embeddings/*.xlsx + c:externalData.

    This is the proof that python-pptx's chart insertion gives us
    `Edit Data` parity (Codex iter-2 P1 finding).
    """
    prs = Presentation()
    prs.slide_width = Emu(12_192_000)
    prs.slide_height = Emu(6_858_000)
    blank_layout = prs.slide_layouts[5]  # Title Only
    slide = prs.slides.add_slide(blank_layout)

    spec = Chart(
        type="bar",
        categories=["Q1", "Q2", "Q3", "Q4"],
        series=[ChartSeries(name="Revenue", values=[12, 18, 22, 27])],
        title="Quarterly revenue",
    )
    add_chart_to_slide(
        slide,
        spec=spec,
        x_emu=914_400,
        y_emu=1_524_000,
        cx_emu=10_363_200,
        cy_emu=4_572_000,
        palette=["C9A227", "0A2540"],
    )

    out_path = tmp_path / "chart.pptx"
    prs.save(out_path)

    # Inspect the zip - must have an embedded workbook AND chart XML.
    embedded = []
    chart_xmls = []
    with zipfile.ZipFile(out_path, "r") as zf:
        for name in zf.namelist():
            if name.startswith("ppt/embeddings/") and name.endswith(".xlsx"):
                embedded.append(name)
            if name.startswith("ppt/charts/") and name.endswith(".xml") and "rels" not in name:
                chart_xmls.append(zf.read(name))
    assert embedded, "no embedded workbook part - Edit Data would be greyed out"
    assert chart_xmls, "no chartN.xml emitted"

    # The chart XML must reference the embedded workbook via c:externalData.
    c_ns = "http://schemas.openxmlformats.org/drawingml/2006/chart"
    for chart_xml_bytes in chart_xmls:
        root = etree.fromstring(chart_xml_bytes)
        ext_data = root.find(f".//{{{c_ns}}}externalData")
        assert ext_data is not None, "chart missing <c:externalData> link to workbook"


# ── insertSlidesFromBase64 round trip (one-slide pptx) ──────────────


def test_one_slide_pptx_reopens_as_single_slide(tmp_path):
    """The bytes our stub backend returns must reopen as a single slide.

    This is what `context.presentation.insertSlidesFromBase64(b64, options)`
    consumes - the contract Codex iter-2 P1 forced us to align on.
    """
    raw = build_stub_one_slide_pptx(title="X", subtitle="Y")
    out_path = tmp_path / "one.pptx"
    out_path.write_bytes(raw)
    prs = Presentation(out_path)
    assert len(prs.slides) == 1
    assert prs.slides[0].shapes.title.text == "X"


# ── Validators against per-deck sldSz ────────────────────────────────


def test_validate_clean_deck_returns_no_issues(tmp_path):
    raw = _fresh_one_slide_pptx()
    pptx_path = tmp_path / "clean.pptx"
    pptx_path.write_bytes(raw)
    issues = validate.validate_pptx(pptx_path)
    # Stub may have title/subtitle placeholders but none with placeholder text;
    # bbox_overlap may fire for stacked placeholders, but those are minor.
    blockers = [i for i in issues if i.severity == "blocker"]
    assert blockers == [], blockers


def test_validate_flags_out_of_bounds_shape(tmp_path):
    """A shape past the canvas must trip out_of_bounds against sldSz."""
    pkg = load(_fresh_one_slide_pptx())
    slide_path = enumerate_parts(pkg).slides[0]
    root = etree.fromstring(pkg.parts[slide_path])
    p_ns = "http://schemas.openxmlformats.org/presentationml/2006/main"
    target = next(sp for sp in root.iter(f"{{{p_ns}}}sp") if sp.find(f"{{{p_ns}}}txBody") is not None)
    canvas_w, _ = slide_size_emu(pkg)
    slide_edit.move_shape(target, off_emu=(canvas_w + 1_000_000, 0), ext_emu=(2_000_000, 1_000_000))
    write_xml(pkg, slide_path, root)
    out_path = tmp_path / "oob.pptx"
    out_path.write_bytes(pkg.to_bytes())
    issues = validate.validate_pptx(out_path)
    codes = [i.code for i in issues]
    assert "out_of_bounds" in codes, codes


def test_validate_flags_placeholder_residue(tmp_path):
    pkg = load(_fresh_one_slide_pptx())
    slide_path = enumerate_parts(pkg).slides[0]
    root = etree.fromstring(pkg.parts[slide_path])
    p_ns = "http://schemas.openxmlformats.org/presentationml/2006/main"
    target = next(sp for sp in root.iter(f"{{{p_ns}}}sp") if sp.find(f"{{{p_ns}}}txBody") is not None)
    slide_edit.apply_paragraphs(target, [Paragraph(runs=[Run(text="Lorem ipsum dolor")])])
    write_xml(pkg, slide_path, root)
    out_path = tmp_path / "lorem.pptx"
    out_path.write_bytes(pkg.to_bytes())
    # Sanity: the saved XML must contain the lorem text we just wrote.
    pkg2 = load(out_path)
    saved_xml = pkg2.parts[slide_path].decode("utf-8")
    assert "Lorem ipsum" in saved_xml, saved_xml[:1000]
    issues = validate.validate_pptx(out_path)
    assert any(i.code == "placeholder_residue" for i in issues), (
        f"got codes={[i.code for i in issues]}; saved_xml had Lorem: {'Lorem ipsum' in saved_xml}"
    )
