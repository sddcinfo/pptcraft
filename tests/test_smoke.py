"""Smoke tests: package imports, CLI shape, manifest emission."""

from __future__ import annotations

import pytest
from click.testing import CliRunner

from ppt_craft.cli import cli


def test_cli_help_runs():
    runner = CliRunner()
    result = runner.invoke(cli, ["--help"])
    assert result.exit_code == 0, result.output
    assert "Local Claude-style PowerPoint add-in" in result.output


def test_cli_subcommands_present():
    runner = CliRunner()
    result = runner.invoke(cli, ["--help"])
    assert result.exit_code == 0, result.output
    for sub in ("serve", "manifest", "cert", "themes", "verify-deck", "explain", "draft"):
        assert sub in result.output, f"missing subcommand {sub} in:\n{result.output}"


def test_manifest_renders_valid_xml(tmp_path):
    """Manifest must round-trip through stdlib xml parser."""
    import xml.etree.ElementTree as ET

    from ppt_craft import manifest as manifest_mod

    xml = manifest_mod.render_manifest(
        host="gb10.local",
        port=3030,
        install_id="00000000-0000-0000-0000-000000000001",
    )
    root = ET.fromstring(xml)
    # OfficeApp root in the appforoffice/1.1 namespace
    assert root.tag.endswith("OfficeApp"), root.tag
    # Id pinned to the supplied UUID
    ns = {"o": "http://schemas.microsoft.com/office/appforoffice/1.1"}
    id_elem = root.find("o:Id", ns)
    assert id_elem is not None and id_elem.text == "00000000-0000-0000-0000-000000000001"
    # Permissions must be ReadWriteDocument
    perm = root.find("o:Permissions", ns)
    assert perm is not None and perm.text == "ReadWriteDocument"
    # PowerPointApi minimum 1.8 declared in both Requirements blocks
    assert "PowerPointApi" in xml
    assert 'MinVersion="1.8"' in xml
    # No keyboard-shortcut artefacts
    assert "shortcuts.json" not in xml
    assert "Office.actions.associate" not in xml


def test_stub_one_slide_pptx_round_trips():
    """Hand-built one-slide PPTX must reopen as a single-slide deck."""
    import io

    from pptx import Presentation

    from ppt_craft.stub_slide import build_stub_one_slide_pptx

    raw = build_stub_one_slide_pptx(title="Hello", subtitle="World")
    prs = Presentation(io.BytesIO(raw))
    assert len(prs.slides) == 1
    slide = prs.slides[0]
    assert slide.shapes.title.text == "Hello"


def test_schema_round_trip():
    """Deck → JSON → Deck preserves slide ids and structure."""
    from ppt_craft import schema

    deck = schema.Deck(
        id="deck-test",
        theme="corporate",
        title="Test Deck",
        slides=[
            schema.Slide(
                id="slide-1",
                layout="title",
                title="Hello",
                body=[schema.Paragraph(runs=[schema.Run(text="hi", bold=True)])],
            )
        ],
    )
    payload = schema.deck_to_json(deck)
    redeck = schema.deck_from_json(payload)
    assert redeck.id == "deck-test"
    assert redeck.slides[0].id == "slide-1"
    assert redeck.slides[0].body[0].runs[0].bold is True
    assert redeck.slide_size_emu == schema.DEFAULT_SLIDE_SIZE_EMU


def test_schema_rejects_bad_color():
    from ppt_craft import schema

    with pytest.raises(schema.SchemaError):
        schema.deck_from_dict(
            {
                "theme": "corporate",
                "slides": [
                    {
                        "layout": "title",
                        "body": [{"runs": [{"text": "x", "color_hex": "not-hex"}]}],
                    }
                ],
            }
        )
