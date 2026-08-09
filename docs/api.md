# API reference

All `/api/*` REST calls require `Authorization: Bearer <token>`. The WebSocket
and the preview/download routes take the token as a `?token=` query parameter
(browsers cannot set headers on a WS upgrade or an `<img>`/anchor request).

## WebSocket: `/api/ws/{session_id}?token=...`

### Client -> server

| kind | fields | effect |
|------|--------|--------|
| `storyline` | `intent`, `theme`, `audience?`, `slide_count?` | Propose a storyline; wait for `build`. |
| `build` | `deck_id` | Build slides for an already-proposed storyline. |
| `draft` | `intent`, `theme`, `slide_count?` | Back-compat: propose then auto-build. |
| `edit_slide` | `deck_id`, `target_slide_id?`, `intent` | Rebuild one slide (replace) or add one (insert). |
| `cancel` | `deck_id` | Stop the active build at the next slide boundary. |
| `reorder` | `deck_id`, `slide_ids` | Reorder live slides to the given order. |
| `delete_slide` | `deck_id`, `slide_id` | Move a slide to the archived list (never deleted). |

Only one generative request (`storyline`/`build`/`draft`/`edit_slide`) runs per
session at a time. A second one while one is active returns `busy`. `reorder` and
`delete_slide` are rejected with `busy` while a build is active.

### Server -> client

| kind | fields | meaning |
|------|--------|---------|
| `hello` | `session_id` | Connection accepted. |
| `deck_open` | `deck_id`, `theme` | A new deck was created. |
| `model_resolved` | `model_id` | The Qwen model id in use. |
| `log` | `text` | Engine progress line. |
| `token` | `deck_id`, `slide_id`, `phase`, `index`, `text` | A streamed answer delta. `phase` is `storyline`/`slide`/`edit`. |
| `storyline_ready` | `deck_id`, `storyline`, `auto_build` | The proposed outline. |
| `slide_ready` | `deck_id`, `slide_id`, `index`, `title`, `layout`, `mode`, `one_slide_pptx_b64` | A built slide. |
| `preview_ready` | `deck_id`, `slide_id`, `preview_url` | A slide PNG is ready. |
| `deck_ready` | `deck_id`, `slides_built`, `download_url` | Build complete. |
| `deck_cancelled` | `deck_id`, `slides_built`, `download_url` | Build stopped; partial kept. |
| `deck_reordered` | `deck_id`, `slide_ids` | Confirmed new order. |
| `slide_archived` | `deck_id`, `slide_id` | Slide moved to the archive. |
| `cancel_ack` | `deck_id` | Cancel received. |
| `busy` | `deck_id`, `stage` | Request rejected; something is already running. |
| `error` | `stage`, `message` | A stage failed. |

## REST

| method + path | purpose |
|---------------|---------|
| `POST /api/session` | Auth probe. Returns `{ok, version}`. |
| `GET /api/health` | Liveness. |
| `GET /api/themes` | Built themes + metadata. |
| `GET /api/decks` | List decks (`deck_id`, `theme`, `intent`, `slides`, `created_ts`). |
| `GET /api/deck/{id}` | One deck: storyline + slide rows. |
| `GET /api/deck/{id}/preview/{slide_id}.png?token=...` | Slide thumbnail. |
| `GET /api/deck/{id}/download.pptx?token=...` | Assembled deck (live slides, then archived after a divider). |
| `GET /manifest.xml` | Office add-in manifest. |
