"""Registry manifest persistence + preview fallback (no LibreOffice)."""

from __future__ import annotations

import pytest

from ppt_craft.registry import DeckRegistry
from ppt_craft.schema import Paragraph, Run, Slide


@pytest.fixture(autouse=True)
def _decks_root(tmp_path, monkeypatch):
    monkeypatch.setattr("ppt_craft.registry.DECKS_ROOT", tmp_path)
    return tmp_path


def test_rehydrate_restores_full_deck_state():
    r1 = DeckRegistry()
    r1.create(deck_id="d1", theme="dark-tech", intent="my brief", audience="execs")
    r1.set_storyline("d1", [{"layout": "title", "title": "Cover", "summary": "x"}])
    r1.add_slide("d1", schema=Slide(id="sA", layout="title", title="Cover"), one_slide_pptx_bytes=b"P")
    r1.add_slide("d1", schema=Slide(id="sB", layout="title_content", title="Body"), one_slide_pptx_bytes=b"Q")
    r1.archive_slide("d1", "sB")

    # A fresh process: rebuild purely from the on-disk manifest.
    r2 = DeckRegistry()
    assert r2.rehydrate() == 1
    deck = r2.get("d1")
    assert deck.theme == "dark-tech"
    assert deck.intent == "my brief"
    assert deck.audience == "execs"
    assert deck.storyline[0]["title"] == "Cover"
    assert [s.slide_id for s in deck.slides] == ["sA"]
    assert [s.slide_id for s in deck.archived] == ["sB"]
    assert deck.slides[0].schema.title == "Cover"
    assert deck.slides[0].one_slide_pptx.exists()


def test_replace_drops_stale_artifact(_decks_root):
    r = DeckRegistry()
    r.create(deck_id="d2", theme="corporate", intent="x", audience=None)
    r.add_slide("d2", schema=Slide(id="old", layout="title", title="Old"), one_slide_pptx_bytes=b"P")
    old_path = _decks_root / "d2" / "slides" / "old.pptx"
    assert old_path.exists()
    r.replace_slide(
        "d2", target_slide_id="old", schema=Slide(id="new", layout="title", title="New"), one_slide_pptx_bytes=b"Q"
    )
    assert not old_path.exists()  # stale file removed
    assert (_decks_root / "d2" / "slides" / "new.pptx").exists()


def test_render_fallback_png_is_written(tmp_path):
    from PIL import Image

    from ppt_craft.preview import render_fallback_png

    out = tmp_path / "p.png"
    render_fallback_png(out, title="Hello", lines=["one", "two"])
    assert out.exists() and out.stat().st_size > 0
    assert Image.open(out).size == (1280, 720)


def test_preview_falls_back_without_libreoffice(monkeypatch):
    from ppt_craft import server_ws
    from ppt_craft.registry import REGISTRY

    REGISTRY.create(deck_id="dp", theme="corporate", intent="x", audience=None)
    row = REGISTRY.add_slide(
        "dp",
        schema=Slide(id="s1", layout="title_content", title="Hi", body=[Paragraph(runs=[Run(text="hello world")])]),
        one_slide_pptx_bytes=b"P",
    )

    def _boom(*a, **k):
        raise RuntimeError("no libreoffice")

    monkeypatch.setattr("ppt_craft.preview.pptx_to_pdf", _boom)
    png = server_ws.render_slide_preview("dp", row)
    assert png is not None and png.exists()
