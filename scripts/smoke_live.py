"""End-to-end live smoke against the running ppt-craft server + Qwen.

Boots the server in-process, opens a WS, sends a small `draft` request,
collects all events for a fixed deadline, prints a summary. Used to
validate the agent loop end-to-end without a browser.

Usage:
    python3 scripts/smoke_live.py --intent 'Test deck' --slides 3 --port 13030
"""

from __future__ import annotations

import argparse
import asyncio
import json
import secrets
import sys
import threading
import time
from pathlib import Path

# sys.path hack: the local src/ is not installed as a package.
sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))


def boot_server(host: str, port: int, token: str) -> threading.Thread:
    import uvicorn

    from ppt_craft.server import AppState, build_app

    state = AppState(auth_token=token, host=host, port=port, qwen_url="http://localhost:8010")
    app = build_app(state)

    def _run() -> None:
        uvicorn.run(app, host=host, port=port, log_level="warning")

    t = threading.Thread(target=_run, daemon=True)
    t.start()
    import socket

    deadline = time.monotonic() + 5
    while time.monotonic() < deadline:
        try:
            with socket.create_connection((host, port), timeout=0.2):
                return t
        except OSError:
            time.sleep(0.1)
    raise RuntimeError("server did not come up in time")


async def run_draft(
    host: str, port: int, token: str, *, intent: str, slides: int, theme: str, deadline_s: float
) -> None:
    import websockets

    url = f"ws://{host}:{port}/api/ws/sess-smoke?token={token}"
    started = time.monotonic()
    events: list[dict] = []
    async with websockets.connect(url) as ws:
        await ws.send(
            json.dumps(
                {
                    "kind": "draft",
                    "intent": intent,
                    "theme": theme,
                    "slide_count": slides,
                }
            )
        )
        while time.monotonic() - started < deadline_s:
            try:
                raw = await asyncio.wait_for(ws.recv(), timeout=deadline_s)
            except TimeoutError:
                break
            try:
                msg = json.loads(raw)
            except Exception:
                continue
            events.append(msg)
            kind = msg.get("kind", "?")
            if kind == "log":
                print(f"  log: {msg.get('text', '')[:120]}")
            elif kind == "model_resolved":
                print(f"  model: {msg.get('model_id')}")
            elif kind == "storyline_ready":
                print(f"  storyline ({len(msg['storyline'])} slides):")
                for i, e in enumerate(msg["storyline"], 1):
                    print(f"    {i}. [{e.get('layout', '?')}] {e.get('title', '?')}")
            elif kind == "slide_ready":
                print(f"  + slide {msg.get('index')} {msg.get('title', '')}")
            elif kind == "preview_ready":
                print(f"  ✓ preview {msg.get('slide_id', '')[:14]}…")
            elif kind == "deck_ready":
                print(f"  done - {msg.get('slides_built')} slides built · {msg.get('download_url', '')}")
                return
            elif kind == "error":
                print(f"  ERROR [{msg.get('stage')}]: {msg.get('message')}")
                return


def main() -> int:
    p = argparse.ArgumentParser()
    p.add_argument("--host", default="127.0.0.1")
    p.add_argument("--port", type=int, default=13030)
    p.add_argument("--intent", default="3-slide internal review of GB10 Q2 capacity")
    p.add_argument("--slides", type=int, default=3)
    p.add_argument("--theme", default="corporate")
    p.add_argument("--deadline", type=float, default=300.0)
    args = p.parse_args()

    token = secrets.token_urlsafe(8)
    print(f"booting server on {args.host}:{args.port} (token={token})")
    boot_server(args.host, args.port, token)
    print(f"running draft: '{args.intent}' ({args.slides} slides, theme={args.theme})")
    asyncio.run(
        run_draft(
            args.host,
            args.port,
            token,
            intent=args.intent,
            slides=args.slides,
            theme=args.theme,
            deadline_s=args.deadline,
        )
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
