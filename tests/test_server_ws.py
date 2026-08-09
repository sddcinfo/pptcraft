"""WebSocket integration: token streaming, ordering, single-flight, cancel.

Uses the FastAPI TestClient with a mocked engine (no live Qwen) and mocked
preview (no LibreOffice).
"""

from __future__ import annotations

import pytest
from fastapi.testclient import TestClient
from starlette.websockets import WebSocketDisconnect

from ppt_craft import engine, server_ws
from ppt_craft.schema import Slide
from ppt_craft.server import AppState, build_app

TOKEN = "test-token"  # noqa: S105  (test fixture token, not a secret)

STORYLINE = [
    {"layout": "title", "title": "Cover", "summary": "cover"},
    {"layout": "title_content", "title": "Body", "summary": "body"},
]


@pytest.fixture
def client(monkeypatch):
    monkeypatch.setattr("ppt_craft.qwen.resolve_model_id", lambda url, timeout=10: "mock-model")
    monkeypatch.setattr(server_ws, "render_slide_preview", lambda *a, **k: None)

    def fake_storyline(*, on_token=None, **kw):
        if on_token:
            on_token("[")
            on_token('{"layout":"title"}]')
        return STORYLINE

    def fake_build(*, storyline_entry, on_token=None, **kw):
        if on_token:
            on_token("drafting ")
            on_token(storyline_entry["title"])
        slide = Slide(id=f"slide-{storyline_entry['title']}", layout="title", title=storyline_entry["title"])
        return slide, b"PPTX", []

    monkeypatch.setattr(engine, "generate_storyline", fake_storyline)
    monkeypatch.setattr(engine, "build_one_slide", fake_build)

    state = AppState(auth_token=TOKEN, host="127.0.0.1", port=3030, qwen_url="http://mock")
    return TestClient(build_app(state))


def _drain_until(ws, target_kinds, *, limit=200):
    """Collect events until one of target_kinds (or 'error') arrives."""
    seen = []
    for _ in range(limit):
        msg = ws.receive_json()
        seen.append(msg)
        if msg["kind"] in target_kinds or msg["kind"] == "error":
            return seen
    raise AssertionError(f"never saw {target_kinds}; got {[m['kind'] for m in seen]}")


def test_ws_requires_token(client):
    with pytest.raises(WebSocketDisconnect):
        with client.websocket_connect("/api/ws/s1?token=wrong") as ws:
            ws.receive_json()


def test_storyline_streams_tokens_before_ready(client):
    with client.websocket_connect(f"/api/ws/s1?token={TOKEN}") as ws:
        assert ws.receive_json()["kind"] == "hello"
        ws.send_json({"kind": "storyline", "intent": "x", "theme": "corporate"})
        seen = _drain_until(ws, {"storyline_ready"})
        kinds = [m["kind"] for m in seen]
        assert "deck_open" in kinds
        assert "token" in kinds
        # tokens precede the terminal storyline_ready (FIFO via the pump).
        assert kinds.index("token") < kinds.index("storyline_ready")
        tok = next(m for m in seen if m["kind"] == "token")
        assert tok["phase"] == "storyline"


def test_draft_builds_slides_and_finishes(client):
    with client.websocket_connect(f"/api/ws/s1?token={TOKEN}") as ws:
        assert ws.receive_json()["kind"] == "hello"
        ws.send_json({"kind": "draft", "intent": "x", "theme": "corporate"})
        seen = _drain_until(ws, {"deck_ready"}, limit=400)
        kinds = [m["kind"] for m in seen]
        assert kinds.count("slide_ready") == len(STORYLINE)
        # a slide-phase token streamed before its slide_ready.
        assert any(m["kind"] == "token" and m["phase"] == "slide" for m in seen)
        ready = seen[-1]
        assert ready["slides_built"] == len(STORYLINE)
        assert "download_url" in ready


def test_reorder_and_archive_after_ready(client):
    with client.websocket_connect(f"/api/ws/s1?token={TOKEN}") as ws:
        assert ws.receive_json()["kind"] == "hello"
        ws.send_json({"kind": "draft", "intent": "x", "theme": "corporate"})
        seen = _drain_until(ws, {"deck_ready"}, limit=400)
        deck_id = seen[-1]["deck_id"]
        slide_ids = [m["slide_id"] for m in seen if m["kind"] == "slide_ready"]
        assert len(slide_ids) == 2

        ws.send_json({"kind": "reorder", "deck_id": deck_id, "slide_ids": list(reversed(slide_ids))})
        r = _drain_until(ws, {"deck_reordered"})[-1]
        assert r["slide_ids"] == list(reversed(slide_ids))

        ws.send_json({"kind": "delete_slide", "deck_id": deck_id, "slide_id": slide_ids[0]})
        a = _drain_until(ws, {"slide_archived"})[-1]
        assert a["slide_id"] == slide_ids[0]


def test_single_flight_rejects_overlapping_generation(client, monkeypatch):
    # Make the build slow so the second request overlaps the first.
    import time

    real = engine.build_one_slide

    def slow_build(**kw):
        time.sleep(0.3)
        return real(**kw)

    monkeypatch.setattr(engine, "build_one_slide", slow_build)
    with client.websocket_connect(f"/api/ws/s1?token={TOKEN}") as ws:
        assert ws.receive_json()["kind"] == "hello"
        ws.send_json({"kind": "draft", "intent": "x", "theme": "corporate"})
        ws.receive_json()  # deck_open (work now in flight)
        ws.send_json({"kind": "draft", "intent": "y", "theme": "corporate"})
        seen = _drain_until(ws, {"busy"}, limit=400)
        assert seen[-1]["kind"] == "busy"
        assert seen[-1]["stage"] == "draft"
