"""Standalone browser UI: routing, registry endpoints, deck assembly."""

from __future__ import annotations

import io
import zipfile

import pytest
from fastapi.testclient import TestClient
from pptx import Presentation

from ppt_craft.assemble import assemble_deck_pptx
from ppt_craft.registry import REGISTRY
from ppt_craft.render import render_one_slide_pptx
from ppt_craft.schema import Paragraph, Run, Slide
from ppt_craft.server import AppState, build_app


@pytest.fixture
def client() -> TestClient:
    state = AppState(auth_token="test-token", host="gb10.local", port=3030, qwen_url="http://localhost:8010")
    return TestClient(build_app(state))


def test_root_serves_standalone_html(client):
    """`/` is the browser app - primary surface."""
    r = client.get("/")
    assert r.status_code == 200
    assert "ppt-craft" in r.text
    assert 'id="chat-form"' in r.text  # the actual SPA, not a placeholder


def test_standalone_alias_redirects(client):
    """`/standalone` is a back-compat alias."""
    r = client.get("/standalone", follow_redirects=False)
    assert r.status_code in (307, 308)
    assert r.headers["location"] in ("/", "http://testserver/")


def test_static_assets_served(client):
    r = client.get("/static/styles.css")
    assert r.status_code == 200
    assert "ppt-craft" in r.text


def test_themes_route_lists_baked_themes(client):
    r = client.get(
        "/api/themes",
        headers={
            "authorization": "Bearer test-token",
            "origin": "https://localhost:3030",
        },
    )
    assert r.status_code == 200
    names = {t["name"] for t in r.json()["themes"]}
    assert {"corporate", "dark-tech", "minimal"} <= names


def test_decks_list_starts_empty(client):
    r = client.get(
        "/api/decks",
        headers={
            "authorization": "Bearer test-token",
            "origin": "https://localhost:3030",
        },
    )
    assert r.status_code == 200
    assert isinstance(r.json()["decks"], list)


def test_preview_404s_when_slide_missing(client):
    r = client.get("/api/deck/missing/preview/x.png?token=test-token")
    assert r.status_code == 404


def test_preview_requires_token(client):
    r = client.get("/api/deck/x/preview/y.png")
    assert r.status_code == 401


def test_assemble_deck_round_trips_via_python_pptx():
    """Multi-slide assembly must reopen with the right slide count."""
    deck = REGISTRY.create(
        deck_id="deck-test",
        theme="corporate",
        intent="test",
        audience=None,
    )
    try:
        slides_in = [
            Slide(id="s-1", layout="title", title="Cover", body=[Paragraph(runs=[Run(text="Subtitle")])]),
            Slide(
                id="s-2", layout="title_content", title="Body", body=[Paragraph(runs=[Run(text="Bullet")], bullet=True)]
            ),
            Slide(id="s-3", layout="title_content", title="Closing", body=[Paragraph(runs=[Run(text="Thanks")])]),
        ]
        for s in slides_in:
            REGISTRY.add_slide(
                deck.deck_id,
                schema=s,
                one_slide_pptx_bytes=render_one_slide_pptx(theme="corporate", slide=s),
            )
        out = assemble_deck_pptx(deck)
        prs = Presentation(io.BytesIO(out))
        assert len(prs.slides) == 3
        # Stable titles
        titles = [sl.shapes.title.text for sl in prs.slides if sl.shapes.title is not None]
        assert "Cover" in titles
        assert "Closing" in titles
    finally:
        # Cleanup - registry is process-wide; remove our test deck.
        REGISTRY._decks.pop("deck-test", None)


def test_download_route_serves_pptx(client, tmp_path):
    deck = REGISTRY.create(
        deck_id="deck-dl",
        theme="minimal",
        intent="dl test",
        audience=None,
    )
    try:
        s = Slide(id="s-x", layout="title", title="Hello", body=[Paragraph(runs=[Run(text="World")])])
        REGISTRY.add_slide(
            deck.deck_id,
            schema=s,
            one_slide_pptx_bytes=render_one_slide_pptx(theme="minimal", slide=s),
        )
        r = client.get("/api/deck/deck-dl/download.pptx?token=test-token")
        assert r.status_code == 200
        assert r.headers["content-type"].startswith(
            "application/vnd.openxmlformats-officedocument.presentationml.presentation"
        )
        # Body is a real PPTX zip with the slide we added.
        assert r.content[:2] == b"PK"
        with zipfile.ZipFile(io.BytesIO(r.content)) as zf:
            slide_xmls = [n for n in zf.namelist() if n.startswith("ppt/slides/slide") and n.endswith(".xml")]
            assert len(slide_xmls) == 1
    finally:
        REGISTRY._decks.pop("deck-dl", None)
