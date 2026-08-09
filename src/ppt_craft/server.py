"""FastAPI HTTPS server - primary surface is the standalone browser UI.

Routes:
- Static: GET / (browser app), /taskpane.html (Office.js), /icon-*.png, /manifest.xml
- API:    POST /api/session, WS /api/ws/{sid}, REST deck routes (preview/download)

The live WebSocket protocol (non-blocking dispatch, token streaming) lives in
`server_ws.py` so this module stays under the file-size ceiling.

Security (per plan §Security):
- Default bind 127.0.0.1; LAN exposure (--host 0.0.0.0) explicit
- Bearer token printed at boot; required on every /api/* call + WS upgrade
- Origin allowlist matches Office Online + localhost/gb10.local
"""

from __future__ import annotations

import base64
import fnmatch
import logging
import secrets
from pathlib import Path
from typing import Any

import uvicorn
from fastapi import (
    APIRouter,
    Depends,
    FastAPI,
    Header,
    HTTPException,
    Query,
    Request,
    Response,
    WebSocket,
    status,
)
from fastapi.responses import FileResponse, HTMLResponse, RedirectResponse
from fastapi.staticfiles import StaticFiles

from ppt_craft import manifest as manifest_mod
from ppt_craft import server_ws
from ppt_craft.registry import REGISTRY

logger = logging.getLogger(__name__)

PKG_ROOT = Path(__file__).parent
STATIC_ROOT = PKG_ROOT / "static"
TASKPANE_DIR = STATIC_ROOT / "taskpane"
STANDALONE_DIR = STATIC_ROOT / "standalone"
TOKEN_FILE = Path.home() / ".local" / "share" / "ppt-craft" / "auth-token"

from ppt_craft.tls import DEFAULT_HOSTS as _CERT_HOSTS

# Origin allowlist: Office hosts (for the taskpane) + every host the
# mkcert SAN cert covers (so a remote browser hitting the GB10 by IP /
# hostname / mDNS name passes the WS upgrade origin check). Both http
# and https - http loopback is allowed for the cert-less DX path.
ALLOWED_ORIGIN_GLOBS = tuple(
    [
        "https://*.officeapps.live.com",
        "https://www.office.com",
        "https://office.com",
    ]
    + [f"https://{h}:*" for h in _CERT_HOSTS]
    + [f"http://{h}:*" for h in _CERT_HOSTS]
)


# ── App state ─────────────────────────────────────────────────────────


class AppState:
    """In-memory bag the app can mutate (auth token, deck registry)."""

    def __init__(self, *, auth_token: str, host: str, port: int, qwen_url: str = "http://localhost:8010") -> None:
        self.auth_token = auth_token
        self.host = host
        self.port = port
        # Local OpenAI-compatible vLLM endpoint.
        self.qwen_url = qwen_url


def _origin_allowed(origin: str | None) -> bool:
    if not origin:
        # Office desktop hosts may omit Origin on some calls; only the
        # taskpane SPA running in PowerPoint Online has a real origin.
        # We accept the missing-origin case but still require the bearer
        # token below, which is the actual security boundary.
        return True
    return any(fnmatch.fnmatchcase(origin, glob) for glob in ALLOWED_ORIGIN_GLOBS)


def make_origin_dependency(state: AppState):
    async def _check(request: Request) -> None:
        origin = request.headers.get("origin")
        if not _origin_allowed(origin):
            raise HTTPException(status.HTTP_403_FORBIDDEN, "origin not allowed")

    return _check


def make_auth_dependency(state: AppState):
    async def _check(authorization: str | None = Header(default=None)) -> None:
        expected = f"Bearer {state.auth_token}"
        if not authorization or not secrets.compare_digest(authorization, expected):
            raise HTTPException(status.HTTP_401_UNAUTHORIZED, "missing or invalid bearer token")

    return _check


# ── Static + manifest routes ──────────────────────────────────────────


def register_static_routes(app: FastAPI, state: AppState) -> None:
    @app.get("/taskpane.html", response_class=HTMLResponse)
    async def taskpane() -> Response:
        path = TASKPANE_DIR / "index.html"
        if not path.exists():
            return HTMLResponse(
                "<h1>taskpane not built yet</h1><p>Run <code>ppt-craft themes build</code> first.</p>",
                status_code=503,
            )
        return FileResponse(path, media_type="text/html")

    @app.get("/", response_class=HTMLResponse)
    async def root() -> Response:
        # Standalone browser UI is the primary surface.
        path = STANDALONE_DIR / "index.html"
        if not path.exists():
            return HTMLResponse(
                "<!doctype html><html><body><h1>ppt-craft</h1>"
                "<p>Standalone UI assets not yet built.</p>"
                "<p>Run <code>ppt-craft themes build</code> on the server.</p>"
                "</body></html>",
                status_code=503,
            )
        return FileResponse(path, media_type="text/html")

    @app.get("/standalone", response_class=HTMLResponse)
    async def standalone_alias() -> Response:
        # Back-compat alias - same content as /.
        return RedirectResponse("/")

    @app.get("/manifest.xml")
    async def manifest_xml() -> Response:
        xml = manifest_mod.render_manifest(host=state.host, port=state.port)
        return Response(content=xml, media_type="application/xml")

    # Static assets (JS / CSS / icons) - both surfaces have their own dirs.
    if TASKPANE_DIR.exists():
        app.mount("/taskpane", StaticFiles(directory=str(TASKPANE_DIR)), name="taskpane_static")
    if STANDALONE_DIR.exists():
        app.mount("/static", StaticFiles(directory=str(STANDALONE_DIR)), name="standalone_static")

    # Serve top-level icons referenced from the manifest (icon-16/32/80.png)
    @app.get("/icon-{size}.png")
    async def icon(size: str) -> Response:
        # size is an icon dimension (e.g. 16/32/80); restrict to digits so the
        # route param can never compose a traversal path.
        if not size.isdigit():
            raise HTTPException(404)
        icon_path = TASKPANE_DIR / f"icon-{size}.png"
        if not icon_path.exists():
            raise HTTPException(404)
        return FileResponse(icon_path, media_type="image/png")


# ── API routes ────────────────────────────────────────────────────────


def register_api_routes(app: FastAPI, state: AppState) -> None:
    auth_dep = make_auth_dependency(state)
    origin_dep = make_origin_dependency(state)
    api = APIRouter(
        prefix="/api",
        dependencies=[Depends(origin_dep), Depends(auth_dep)],
    )

    @api.post("/session")
    async def session_init() -> dict:
        # Auth + origin already checked by router-level deps.
        return {"ok": True, "version": "0.1.0"}

    # Stub: critical-path proof. Returns a hand-built one-slide PPTX
    # so we can validate the Office.js insertSlidesFromBase64 round-trip
    # before committing to the full OOXML pipeline (plan §Critical-path proof).
    @api.post("/deck/{deck_id}/edit-slide")
    async def edit_slide_stub(deck_id: str, body: dict[str, Any]) -> dict:
        from ppt_craft.stub_slide import build_stub_one_slide_pptx

        title = body.get("title", "Hello from local Qwen")
        subtitle = body.get("subtitle", f"deck={deck_id}")
        pptx_bytes = build_stub_one_slide_pptx(title=title, subtitle=subtitle)
        return {
            "deck_id": deck_id,
            "target_slide_id": body.get("target_slide_id"),
            "mode": body.get("mode", "insert"),
            "one_slide_pptx_b64": base64.b64encode(pptx_bytes).decode("ascii"),
        }

    @api.get("/health")
    async def health() -> dict:
        return {"ok": True}

    @api.get("/themes")
    async def themes_route() -> dict:
        from ppt_craft.themes import list_themes

        return {"themes": [{"name": n, "built": ok, "info": info} for n, ok, info in list_themes()]}

    # ── Deck registry routes (standalone UI talks to these) ─────────

    @api.get("/decks")
    async def list_decks() -> dict:
        decks = REGISTRY.list()
        return {
            "decks": [
                {
                    "deck_id": d.deck_id,
                    "theme": d.theme,
                    "intent": d.intent,
                    "slides": len(d.slides),
                    "created_ts": d.created_ts,
                }
                for d in decks
            ]
        }

    @api.get("/deck/{deck_id}")
    async def get_deck(deck_id: str) -> dict:
        d = REGISTRY.get(deck_id)
        if d is None:
            raise HTTPException(404, "deck not found")
        return {
            "deck_id": d.deck_id,
            "theme": d.theme,
            "intent": d.intent,
            "audience": d.audience,
            "storyline": d.storyline,
            "slides": [
                {
                    "slide_id": s.slide_id,
                    "index": s.index,
                    "title": s.title,
                    "layout": s.layout,
                    "preview_ready": s.preview_png is not None,
                }
                for s in d.slides
            ],
        }

    app.include_router(api)

    # Per-deck preview PNG - separate from the auth'd router so we can
    # serve via <img src=...> without the browser sending Authorization
    # headers. Token comes via ?token=... query param.
    @app.get("/api/deck/{deck_id}/preview/{slide_id}.png")
    async def slide_preview(deck_id: str, slide_id: str, token: str = Query(default="")) -> Response:
        if not secrets.compare_digest(token, state.auth_token):
            raise HTTPException(401)
        d = REGISTRY.get(deck_id)
        if d is None:
            raise HTTPException(404, "deck not found")
        row = d.by_id(slide_id)
        if row is None or row.preview_png is None or not row.preview_png.exists():
            raise HTTPException(404, "preview not ready")
        return FileResponse(row.preview_png, media_type="image/png")

    @app.get("/api/deck/{deck_id}/download.pptx")
    async def download_deck(
        deck_id: str,
        token: str = Query(default=""),
        authorization: str | None = Header(default=None),
    ) -> Response:
        # Prefer the Authorization header (programmatic fetches, e.g. the
        # taskpane, can set it; query tokens leak into access/proxy logs and
        # history). The ?token= form stays for the standalone page's anchor
        # download, which cannot carry headers.
        header_ok = bool(authorization) and secrets.compare_digest(
            authorization, f"Bearer {state.auth_token}"
        )
        if not header_ok and not secrets.compare_digest(token, state.auth_token):
            raise HTTPException(401)
        d = REGISTRY.get(deck_id)
        if d is None:
            raise HTTPException(404, "deck not found")
        from ppt_craft.assemble import assemble_deck_pptx

        pptx_bytes = assemble_deck_pptx(d)
        filename = f"{deck_id}.pptx"
        return Response(
            content=pptx_bytes,
            media_type=("application/vnd.openxmlformats-officedocument.presentationml.presentation"),
            headers={"content-disposition": f'attachment; filename="{filename}"'},
        )

    # WebSocket - auth via ?token=... query string (browsers can't set custom
    # headers on the WS upgrade). The session loop + engine streaming live in
    # server_ws.run_session (non-blocking dispatch, token coalescing).
    @app.websocket("/api/ws/{session_id}")
    async def websocket(websocket: WebSocket, session_id: str, token: str = Query(default="")) -> None:
        if not secrets.compare_digest(token, state.auth_token):
            await websocket.close(code=4401)
            return
        origin = websocket.headers.get("origin")
        if not _origin_allowed(origin):
            await websocket.close(code=4403)
            return
        await websocket.accept()
        await server_ws.run_session(websocket, session_id, state)


# ── App factory + uvicorn entrypoint ──────────────────────────────────


def build_app(state: AppState) -> FastAPI:
    app = FastAPI(title="ppt-craft", version="0.1.0")
    register_static_routes(app, state)
    register_api_routes(app, state)
    return app


def _resolve_token(explicit: str | None, *, rotate: bool) -> str:
    """A stable bearer token across restarts so existing UI links keep working.

    Precedence: explicit (--token) > persisted file (unless --rotate-token) >
    freshly generated (then persisted).
    """
    if explicit:
        return explicit
    if not rotate and TOKEN_FILE.exists():
        existing = TOKEN_FILE.read_text().strip()
        if existing:
            return existing
    token = secrets.token_urlsafe(24)
    TOKEN_FILE.parent.mkdir(parents=True, exist_ok=True)
    TOKEN_FILE.write_text(token)
    TOKEN_FILE.chmod(0o600)
    return token


def serve(
    *,
    host: str,
    port: int,
    ssl_keyfile: Path | None,
    ssl_certfile: Path | None,
    auth_token: str | None = None,
    rotate_token: bool = False,
    qwen_url: str = "http://localhost:8010",
) -> None:
    """Boot the server. Prints the (persisted) auth token + restores prior decks."""
    token = _resolve_token(auth_token, rotate=rotate_token)
    restored = REGISTRY.rehydrate()
    if restored:
        print(f"ppt-craft - restored {restored} deck(s) from disk")
    state = AppState(auth_token=token, host=host, port=port, qwen_url=qwen_url)
    app = build_app(state)

    scheme = "https" if (ssl_keyfile and ssl_certfile) else "http"
    print(f"ppt-craft - auth token: {token}")
    print(f"  qwen backend: {qwen_url}")
    print(f"  browser app:  {scheme}://{host}:{port}/?token={token}")
    if scheme == "https":
        print(f"  taskpane:     {scheme}://{host}:{port}/taskpane.html  (sideload via /manifest.xml)")
        print(f"  manifest:     {scheme}://{host}:{port}/manifest.xml")
    else:
        print("  taskpane:     (HTTPS required - run `ppt-craft cert init` to enable)")

    uvicorn.run(
        app,
        host=host,
        port=port,
        ssl_keyfile=str(ssl_keyfile) if ssl_keyfile else None,
        ssl_certfile=str(ssl_certfile) if ssl_certfile else None,
        log_level="info",
    )
