"""Server route smoke tests - auth, origin allowlist, manifest endpoint."""

from __future__ import annotations

import pytest
from fastapi.testclient import TestClient

from ppt_craft.server import AppState, build_app


@pytest.fixture
def client() -> TestClient:
    state = AppState(auth_token="test-token", host="gb10.local", port=3030, qwen_url="http://localhost:8010")
    app = build_app(state)
    return TestClient(app)


def test_root_returns_html(client):
    r = client.get("/")
    assert r.status_code == 200
    assert "ppt-craft" in r.text


def test_taskpane_html_served(client):
    r = client.get("/taskpane.html")
    # Either the real SPA shell or the pre-build placeholder - both 2xx-ish
    assert r.status_code in (200, 503)


def test_manifest_xml_route(client):
    r = client.get("/manifest.xml")
    assert r.status_code == 200
    assert r.headers["content-type"].startswith("application/xml")
    assert "OfficeApp" in r.text
    assert 'MinVersion="1.8"' in r.text


def test_session_requires_bearer(client):
    r = client.post(
        "/api/session",
        headers={
            "origin": "https://localhost:3030",
        },
    )
    assert r.status_code == 401


def test_session_rejects_bad_origin(client):
    r = client.post(
        "/api/session",
        headers={
            "authorization": "Bearer test-token",
            "origin": "https://evil.example.com",
        },
    )
    assert r.status_code == 403


def test_session_accepts_office_origin_and_token(client):
    r = client.post(
        "/api/session",
        headers={
            "authorization": "Bearer test-token",
            "origin": "https://word-edit.officeapps.live.com",
        },
    )
    assert r.status_code == 200
    assert r.json()["ok"] is True


def test_health_route_authed(client):
    r = client.get(
        "/api/health",
        headers={
            "authorization": "Bearer test-token",
            "origin": "https://localhost:3030",
        },
    )
    assert r.status_code == 200


def test_edit_slide_stub_returns_pptx_b64(client):
    r = client.post(
        "/api/deck/demo/edit-slide",
        headers={
            "authorization": "Bearer test-token",
            "origin": "https://localhost:3030",
        },
        json={"title": "Hello", "subtitle": "World"},
    )
    assert r.status_code == 200
    body = r.json()
    assert "one_slide_pptx_b64" in body
    # Decode + sanity-check: it's a real ZIP (PPTX = ZIP archive).
    import base64

    raw = base64.b64decode(body["one_slide_pptx_b64"])
    assert raw[:2] == b"PK"
