"""WebSocket session: non-blocking dispatch, token streaming, single-flight.

The HTTP/REST surface stays in `server.py`; this module owns the live WS
protocol so `server.py` stays under the file-size ceiling.

Design (per plan Phase 2c):
- The receive loop never blocks on a build. Generative requests
  (storyline/build/draft/edit_slide) run as background tasks per session, so
  `cancel` is read and honoured mid-build.
- Single-flight: one generative task per session at a time; overlapping
  requests are rejected with a `busy` event.
- Ordering + backpressure: every outbound event (tokens + control) flows
  through one ordered queue drained by a single `_pump` task. That keeps one
  `send_json` in flight at a time and coalesces a token backlog into one send,
  while a terminal event never overtakes its own tokens.
"""

from __future__ import annotations

import asyncio
import base64
import logging

from fastapi import WebSocket, WebSocketDisconnect

from ppt_craft.registry import REGISTRY, SlideRow

logger = logging.getLogger(__name__)

GENERATIVE_KINDS = ("storyline", "build", "draft", "edit_slide")


def _tok_key(p: dict) -> tuple:
    return (p.get("deck_id"), p.get("slide_id"), p.get("phase"), p.get("index"))


def _merge_tokens(batch: list[dict]) -> list[dict]:
    """Merge consecutive same-context token payloads; order is preserved.

    Coalesces a backlog of token deltas into one send each, while leaving
    control events (slide_ready, deck_ready, ...) exactly where they sit in
    the stream so a terminal event never overtakes its own tokens.
    """
    out: list[dict] = []
    for p in batch:
        if p.get("kind") == "token" and out and out[-1].get("kind") == "token" and _tok_key(out[-1]) == _tok_key(p):
            out[-1] = {**out[-1], "text": out[-1]["text"] + p["text"]}
        else:
            out.append(p)
    return out


class WsSession:
    """One browser/taskpane WebSocket connection.

    All outbound events (tokens + control) flow through one ordered queue
    drained by a single `_pump` task, so there is only ever one `send_json`
    in flight (backpressure) and FIFO ordering holds across token/control.
    """

    def __init__(self, ws: WebSocket, state, loop: asyncio.AbstractEventLoop) -> None:
        self.ws = ws
        self.state = state
        self.loop = loop
        self._outbox: asyncio.Queue[dict] = asyncio.Queue()
        self._closed = False
        self._active: asyncio.Task | None = None
        self._pump: asyncio.Task | None = None

    # ── outbound plumbing ───────────────────────────────────────────

    def send_threadsafe(self, payload: dict) -> None:
        """Enqueue an event from the worker thread (ordered, non-blocking)."""
        if self._closed:
            return
        try:
            self.loop.call_soon_threadsafe(self._outbox.put_nowait, payload)
        except RuntimeError:
            pass

    def token_sink(self, *, deck_id, slide_id=None, phase: str, index=None):
        def _push(text: str) -> None:
            if text:
                self.send_threadsafe(
                    {
                        "kind": "token",
                        "deck_id": deck_id,
                        "slide_id": slide_id,
                        "phase": phase,
                        "index": index,
                        "text": text,
                    }
                )

        return _push

    async def _pump_loop(self) -> None:
        try:
            while True:
                first = await self._outbox.get()
                batch = [first]
                while True:
                    try:
                        batch.append(self._outbox.get_nowait())
                    except asyncio.QueueEmpty:
                        break
                for payload in _merge_tokens(batch):
                    await self.ws.send_json(payload)
        except WebSocketDisconnect, RuntimeError, asyncio.CancelledError:
            self._closed = True

    # ── dispatch ────────────────────────────────────────────────────

    async def send(self, payload: dict) -> None:
        """Enqueue an event from the event loop (kept ordered behind the pump)."""
        await self._outbox.put(payload)

    async def dispatch_generative(self, kind: str, msg: dict) -> None:
        # Single-flight: one generative task per session; overlaps -> busy.
        if self._active is not None and not self._active.done():
            await self.send({"kind": "busy", "deck_id": msg.get("deck_id"), "stage": kind})
            return
        self._active = asyncio.create_task(self._run_generative(kind, msg))

    async def _run_generative(self, kind: str, msg: dict) -> None:
        try:
            await self.loop.run_in_executor(None, lambda: self._worker(kind, msg))
        except Exception as exc:
            self.send_threadsafe({"kind": "error", "stage": "fatal", "message": str(exc)})
        finally:
            self._active = None

    async def close(self) -> None:
        self._closed = True
        if self._pump is not None:
            self._pump.cancel()
        if self._active is not None and not self._active.done():
            self._active.cancel()

    # ── worker (runs on a thread; uses send_threadsafe + token sinks) ──

    def _worker(self, kind: str, msg: dict) -> None:
        from ppt_craft.qwen import QwenError, resolve_model_id

        try:
            model_id = resolve_model_id(self.state.qwen_url, timeout=10)
        except QwenError as e:
            self.send_threadsafe({"kind": "error", "stage": "warmup", "message": str(e)})
            return

        if kind in ("storyline", "draft"):
            self._do_storyline(msg, model_id, auto_build=(kind == "draft"))
        elif kind == "build":
            self._do_build(msg, model_id)
        elif kind == "edit_slide":
            self._do_edit(msg, model_id)

    def _do_storyline(self, msg: dict, model_id: str, *, auto_build: bool) -> None:
        import uuid

        from ppt_craft import engine

        intent = msg.get("intent", "")
        theme = msg.get("theme", "corporate")
        audience = msg.get("audience")
        raw_count = msg.get("slide_count")
        slide_count = int(raw_count) if raw_count not in (None, "", 0) else None
        deck_id = msg.get("deck_id") or f"deck-{uuid.uuid4().hex[:12]}"
        REGISTRY.create(deck_id=deck_id, theme=theme, intent=intent, audience=audience)

        send = self.send_threadsafe
        send({"kind": "deck_open", "deck_id": deck_id, "theme": theme})
        send({"kind": "model_resolved", "model_id": model_id})
        try:
            storyline = engine.generate_storyline(
                intent=intent,
                theme=theme,
                audience=audience,
                slide_count=slide_count,
                qwen_url=self.state.qwen_url,
                model_id=model_id,
                on_token=self.token_sink(deck_id=deck_id, phase="storyline"),
                log=lambda s: send({"kind": "log", "text": s}),
            )
        except Exception as e:
            send({"kind": "error", "stage": "storyline", "message": str(e)})
            return
        REGISTRY.set_storyline(deck_id, storyline)
        send({"kind": "storyline_ready", "deck_id": deck_id, "storyline": storyline, "auto_build": auto_build})
        if auto_build:
            self._build_storyline(deck_id, storyline, model_id)

    def _do_build(self, msg: dict, model_id: str) -> None:
        deck_id = msg.get("deck_id")
        deck = REGISTRY.get(deck_id) if deck_id else None
        if deck is None:
            self.send_threadsafe({"kind": "error", "stage": "build", "message": f"unknown deck_id: {deck_id}"})
            return
        if not deck.storyline:
            self.send_threadsafe({"kind": "error", "stage": "build", "message": "no storyline - propose one first"})
            return
        REGISTRY.clear_cancel(deck_id)
        self._build_storyline(deck_id, deck.storyline, model_id)

    def _build_storyline(self, deck_id: str, storyline: list[dict], model_id: str) -> None:
        from ppt_craft import engine

        deck = REGISTRY.get(deck_id)
        if deck is None:
            self.send_threadsafe({"kind": "error", "stage": "build", "message": "deck vanished"})
            return
        REGISTRY.set_build_active(deck_id, True)
        scratch = deck.out_dir / "scratch"
        scratch.mkdir(exist_ok=True)
        send = self.send_threadsafe
        built_titles: list[str] = []
        cancelled = False
        try:
            for i, entry in enumerate(storyline):
                if REGISTRY.is_cancelled(deck_id):
                    cancelled = True
                    send({"kind": "log", "text": f"[engine] cancel requested - stopping at slide {i}"})
                    break
                try:
                    slide, pptx_bytes, _iters = engine.build_one_slide(
                        intent=deck.intent,
                        theme=deck.theme,
                        audience=deck.audience,
                        storyline_entry=entry,
                        prior_titles=built_titles,
                        qwen_url=self.state.qwen_url,
                        model_id=model_id,
                        scratch=scratch,
                        on_token=self.token_sink(deck_id=deck_id, phase="slide", index=i),
                        log=lambda s: send({"kind": "log", "text": s}),
                    )
                except Exception as e:
                    send({"kind": "error", "stage": "slide", "index": i, "message": str(e)})
                    continue
                if REGISTRY.is_cancelled(deck_id):
                    cancelled = True
                    send({"kind": "log", "text": f"[engine] cancel observed after slide {i + 1} build"})
                    break
                built_titles.append(slide.title)
                slide_row = REGISTRY.add_slide(deck_id, schema=slide, one_slide_pptx_bytes=pptx_bytes)
                self._emit_slide(deck_id, slide_row, mode="insert")
        finally:
            REGISTRY.set_build_active(deck_id, False)

        terminal = "deck_cancelled" if cancelled else "deck_ready"
        send(
            {
                "kind": terminal,
                "deck_id": deck_id,
                "slides_built": len(built_titles),
                "download_url": f"/api/deck/{deck_id}/download.pptx?token={self.state.auth_token}",
            }
        )

    def _do_edit(self, msg: dict, model_id: str) -> None:
        from ppt_craft import engine

        deck_id = msg.get("deck_id")
        target_slide_id = msg.get("target_slide_id")
        intent = msg.get("intent", "")
        deck = REGISTRY.get(deck_id) if deck_id else None
        if deck is None:
            self.send_threadsafe({"kind": "error", "stage": "edit", "message": "edit_slide requires a known deck_id"})
            return
        target_row = deck.by_id(target_slide_id) if target_slide_id else None
        send = self.send_threadsafe
        scratch = deck.out_dir / "scratch"
        scratch.mkdir(exist_ok=True)
        storyline_entry = {
            "layout": (target_row.layout if target_row else msg.get("layout", "title_content")),
            "title": (target_row.title if target_row else msg.get("hint_title", intent[:60])),
            "summary": intent,
        }
        prior_titles = [s.title for s in deck.slides if s.slide_id != target_slide_id]
        REGISTRY.set_build_active(deck_id, True)
        try:
            slide, pptx_bytes, _iters = engine.build_one_slide(
                intent=intent,
                theme=deck.theme,
                audience=deck.audience,
                storyline_entry=storyline_entry,
                prior_titles=prior_titles,
                qwen_url=self.state.qwen_url,
                model_id=model_id,
                scratch=scratch,
                on_token=self.token_sink(deck_id=deck_id, slide_id=target_slide_id, phase="edit"),
                log=lambda s: send({"kind": "log", "text": s}),
            )
        except Exception as e:
            send({"kind": "error", "stage": "edit", "message": str(e)})
            return
        finally:
            REGISTRY.set_build_active(deck_id, False)

        mode = "replace" if target_slide_id else "insert"
        if mode == "replace":
            row = REGISTRY.replace_slide(
                deck_id, target_slide_id=target_slide_id, schema=slide, one_slide_pptx_bytes=pptx_bytes
            )
        else:
            row = REGISTRY.add_slide(deck_id, schema=slide, one_slide_pptx_bytes=pptx_bytes)
        self._emit_slide(deck_id, row, mode=mode, target_slide_id=target_slide_id)

    def _emit_slide(self, deck_id: str, row: SlideRow, *, mode: str, target_slide_id: str | None = None) -> None:
        send = self.send_threadsafe
        payload = {
            "kind": "slide_ready",
            "deck_id": deck_id,
            "index": row.index,
            "slide_id": row.slide_id,
            "title": row.title,
            "layout": row.layout,
            "mode": mode,
            "one_slide_pptx_b64": base64.b64encode(row.one_slide_pptx.read_bytes()).decode("ascii"),
        }
        if target_slide_id is not None:
            payload["target_slide_id"] = target_slide_id
        send(payload)
        png = render_slide_preview(deck_id, row)
        if png is not None:
            send(
                {
                    "kind": "preview_ready",
                    "deck_id": deck_id,
                    "slide_id": row.slide_id,
                    "preview_url": f"/api/deck/{deck_id}/preview/{row.slide_id}.png?token={self.state.auth_token}",
                }
            )


def render_slide_preview(deck_id: str, slide_row: SlideRow):
    """Render the slide's one-slide .pptx -> PNG (unoserver/libreoffice).

    Returns the PNG path on success, or None on failure (preview just won't
    show; not fatal for the slide_ready flow).
    """
    from ppt_craft.preview import _render_one_page, pdf_page_count, pptx_to_pdf

    deck = REGISTRY.get(deck_id)
    if deck is None:
        return None
    preview_dir = deck.out_dir / "preview"
    pdf_dir = deck.out_dir / "pdf"
    pdf_dir.mkdir(exist_ok=True)
    png_path = preview_dir / f"{slide_row.slide_id}.png"
    try:
        pdf_path = pptx_to_pdf(slide_row.one_slide_pptx, pdf_dir)
        if pdf_page_count(pdf_path) < 1:
            return _fallback_preview(deck, slide_row, png_path)
        _render_one_page(pdf_path, 1, png_path)
        REGISTRY.set_preview(deck_id, slide_row.slide_id, png_path)
        return png_path
    except Exception as exc:
        logger.warning("preview render failed for %s/%s: %s (using fallback)", deck_id, slide_row.slide_id, exc)
        return _fallback_preview(deck, slide_row, png_path)


def _fallback_preview(deck, slide_row: SlideRow, png_path):
    """Pillow text preview when LibreOffice/unoserver is unavailable."""
    from ppt_craft.preview import render_fallback_png
    from ppt_craft.render import _accents_for, _theme_meta

    schema = slide_row.schema
    lines = ["".join(r.text for r in p.runs) for p in schema.body if any(r.text.strip() for r in p.runs)]
    try:
        accents = _accents_for(_theme_meta(deck.theme))
    except Exception:
        accents = []
    accent = accents[0] if accents else "1F4E79"
    try:
        render_fallback_png(png_path, title=schema.title or "(untitled)", lines=lines, accent_hex=accent)
    except Exception as exc:
        logger.warning("fallback preview failed for %s: %s", slide_row.slide_id, exc)
        return None
    REGISTRY.set_preview(deck.deck_id, slide_row.slide_id, png_path)
    return png_path


async def _handle_slide_op(session: WsSession, kind: str, msg: dict) -> None:
    """Non-generative slide ops (reorder / delete-to-archive).

    Rejected while a build is appending slides so a partial deck can't be
    reshuffled mid-build (the ordering would be undefined).
    """
    deck_id = msg.get("deck_id")
    deck = REGISTRY.get(deck_id) if deck_id else None
    if deck is None:
        await session.send({"kind": "error", "stage": kind, "message": f"unknown deck_id: {deck_id}"})
        return
    if REGISTRY.is_build_active(deck_id):
        await session.send({"kind": "busy", "deck_id": deck_id, "stage": kind})
        return
    if kind == "reorder":
        slide_ids = list(msg.get("slide_ids") or [])
        REGISTRY.reorder_slides(deck_id, slide_ids)
        await session.send(
            {"kind": "deck_reordered", "deck_id": deck_id, "slide_ids": [s.slide_id for s in deck.slides]}
        )
    else:  # delete_slide -> archive
        slide_id = msg.get("slide_id")
        ok = REGISTRY.archive_slide(deck_id, slide_id)
        if not ok:
            await session.send({"kind": "error", "stage": "delete_slide", "message": f"unknown slide: {slide_id}"})
            return
        await session.send({"kind": "slide_archived", "deck_id": deck_id, "slide_id": slide_id})


async def run_session(websocket: WebSocket, session_id: str, state) -> None:
    """Drive one accepted WebSocket: non-blocking dispatch + ordered outbox.

    Every outbound event (hello, tokens, control, errors) flows through the
    session pump, so there is one send_json in flight at a time and ordering
    holds across token and control events.
    """
    loop = asyncio.get_running_loop()
    session = WsSession(websocket, state, loop)
    session._pump = asyncio.create_task(session._pump_loop())
    try:
        await session.send({"kind": "hello", "session_id": session_id})
        while True:
            msg = await websocket.receive_json()
            kind = msg.get("kind")
            if kind in GENERATIVE_KINDS:
                await session.dispatch_generative(kind, msg)
            elif kind == "cancel":
                deck_id = msg.get("deck_id")
                if deck_id and REGISTRY.request_cancel(deck_id):
                    await session.send({"kind": "cancel_ack", "deck_id": deck_id})
                else:
                    await session.send({"kind": "error", "stage": "cancel", "message": f"unknown deck_id: {deck_id}"})
            elif kind in ("reorder", "delete_slide"):
                await _handle_slide_op(session, kind, msg)
            else:
                await session.send({"kind": "echo", "msg": msg})
    except WebSocketDisconnect, RuntimeError:
        # RuntimeError: client closed mid-receive on newer Starlette.
        return
    finally:
        await session.close()
