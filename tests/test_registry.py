"""Registry reorder + archive-to-never-delete semantics."""

from __future__ import annotations

import pytest

from ppt_craft.registry import DeckRegistry
from ppt_craft.schema import Slide


def _slide(i: int) -> Slide:
    return Slide(id=f"s{i}", layout="title", title=f"T{i}")


@pytest.fixture
def reg(tmp_path, monkeypatch):
    monkeypatch.setattr("ppt_craft.registry.DECKS_ROOT", tmp_path)
    r = DeckRegistry()
    r.create(deck_id="d1", theme="corporate", intent="x", audience=None)
    for i in range(3):
        r.add_slide("d1", schema=_slide(i), one_slide_pptx_bytes=b"PPTX")
    return r


def test_reorder_slides_reindexes(reg):
    reg.reorder_slides("d1", ["s2", "s0", "s1"])
    deck = reg.get("d1")
    assert [s.slide_id for s in deck.slides] == ["s2", "s0", "s1"]
    assert [s.index for s in deck.slides] == [0, 1, 2]


def test_reorder_keeps_unlisted_slides_at_end(reg):
    reg.reorder_slides("d1", ["s2"])  # only mention one
    deck = reg.get("d1")
    assert deck.slides[0].slide_id == "s2"
    assert {s.slide_id for s in deck.slides} == {"s0", "s1", "s2"}


def test_archive_slide_moves_not_deletes(reg):
    assert reg.archive_slide("d1", "s1") is True
    deck = reg.get("d1")
    assert [s.slide_id for s in deck.slides] == ["s0", "s2"]
    assert [s.index for s in deck.slides] == [0, 1]
    assert [s.slide_id for s in deck.archived] == ["s1"]


def test_archive_unknown_slide_returns_false(reg):
    assert reg.archive_slide("d1", "nope") is False
