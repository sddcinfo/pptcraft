# Architecture

ppt-craft is a local "Claude-for-PowerPoint" add-in. It runs a FastAPI server on
the GB10 that talks to the shared local Qwen3.6 vLLM backend, and serves two
front-ends: a standalone browser UI and an Office.js taskpane for PowerPoint.

```
 Browser UI (/)                 PowerPoint taskpane (/taskpane.html)
      |  WebSocket /api/ws/{sid}        |  WebSocket + Office.js
      +----------------+----------------+
                       |
            FastAPI server (server.py)
            - static + REST + WS upgrade
                       |
            WS session (server_ws.py)
            - non-blocking dispatch, single-flight, token pump
                       |
            Engine (engine.py)
            storyline -> per-slide draft -> validate -> repair -> critique
              |                 |                 |
           qwen.py          render.py         ooxml/validate.py
        (vLLM client)   (Slide -> .pptx)     (geometry/placeholder)
                       |
            Registry (registry.py) + manifest on disk
                       |
            Assemble (assemble.py) -> deck.pptx
```

## Request flow (standalone, propose then build)

1. The user types a brief. The browser sends `{kind: "storyline", intent, theme}`.
2. `server_ws` launches a background worker. `engine.generate_storyline` calls
   Qwen and streams answer tokens back as `token` events; the final list returns
   as `storyline_ready`.
3. The user approves. The browser sends `{kind: "build", deck_id}`.
4. For each storyline entry `engine.build_one_slide` drafts a single-slide JSON,
   `render.render_slide_into` materialises it to a one-slide `.pptx`,
   `ooxml/validate` checks geometry/placeholders, the engine repairs on failure,
   then runs an LLM content critique. Each finished slide is emitted as
   `slide_ready` (+ `preview_ready` once the PNG renders).
5. `deck_ready` closes the build. `/api/deck/{id}/download.pptx` assembles the
   full deck via `assemble.assemble_deck_pptx`.

The taskpane uses the back-compat `draft` kind (storyline + auto-build) and
inserts each `slide_ready` into the live presentation through Office.js
`insertSlidesFromBase64`.

## Module responsibilities

| Module | Responsibility |
|--------|----------------|
| `server.py` | App factory, auth/origin, static + REST routes, WS upgrade shell |
| `server_ws.py` | WS session: non-blocking dispatch, single-flight, token pump, build/edit/reorder/archive |
| `engine.py` | Orchestration: storyline, per-slide draft + repair + critique, full-deck `run_draft` |
| `qwen.py` | vLLM client: `chat`, `chat_stream`, `warmup`, `resolve_model_id` |
| `render.py` | One `Slide` schema -> one-slide `.pptx` (`render_slide_into`) |
| `ooxml/layouts.py` | Layout-aware placement (two_column, image_text, divider/closing) |
| `ooxml/visuals.py` | `icon_grid` and `diagram` autoshape visuals |
| `ooxml/charts.py` | Native charts with an embedded workbook |
| `ooxml/validate.py` | Geometry / overlap / placeholder validators |
| `assemble.py` | Flatten slides (+ archived) into one openable deck |
| `registry.py` | Deck/slide store + durable `registry.json` manifest + rehydrate |
| `preview.py` | `.pptx` -> PDF -> PNG, with a Pillow text fallback |
| `schema.py` | Deck/Slide/Visual data model + JSON coercion |
| `prompts.py` | Byte-stable system prompt (schema + few-shots) |

## Concurrency model

The engine is synchronous and runs on a worker thread (`run_in_executor`), so the
WebSocket receive loop stays responsive: `cancel` is read mid-build. One
generative task runs per session at a time (single-flight); a second request
gets a `busy` event. All outbound events flow through one ordered queue drained
by a single pump task, so token deltas and control events stay in order and only
one `send_json` is in flight at a time.

## Persistence

Every registry mutation rewrites `~/.local/share/ppt-craft/decks/<deck_id>/registry.json`.
On boot `serve()` calls `REGISTRY.rehydrate()` to rebuild state from those
manifests, so decks survive a restart. The bearer token is persisted too, so the
printed browser link keeps working across restarts.
