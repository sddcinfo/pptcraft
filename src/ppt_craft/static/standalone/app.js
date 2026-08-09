// ppt-craft standalone - primary browser interface.
//
// Agentic chat flow:
// user types → ws.send({kind:"draft"|"edit_slide"})
// server emits storyline_ready → render outline + tiles
// server emits slide_ready (per slide) → tile state = building
// server emits preview_ready → tile gets PNG thumbnail
// server emits deck_ready → enable Download .pptx
// Click any tile to select; the next chat turn becomes "edit_slide".

const $ = (id) => document.getElementById(id);
const TOKEN_KEY = "ppt-craft-token";
const DECK_KEY = "ppt-craft-deck-id";
const SESSION_ID = `sess-${crypto.randomUUID().slice(0, 8)}`;

// State
const state = {
  token: "",
  ws: null,
  deckId: null,
  theme: "corporate",
  storyline: [],
  slides: new Map(),     // slide_id → {index, title, layout, previewUrl}
  selectedSlideId: null,
  downloadUrl: null,
  // Lifecycle: idle → proposing → awaiting_approval → building → done|cancelled
  phase: "idle",
};

// ── Boot ──────────────────────────────────────────────────────────

function bootstrap() {
  const urlToken = new URLSearchParams(location.search).get("token");
  state.token = urlToken || localStorage.getItem(TOKEN_KEY) || "";
  if (urlToken) {
    localStorage.setItem(TOKEN_KEY, urlToken);
    // The token must not linger in the address bar (screenshots, sharing).
    history.replaceState(null, "", location.pathname);
  }
  if (!state.token) {
    promptForToken();
    return;
  }
  state.theme = $("theme-select").value;
  setStatus("connecting…", "pending");
  connectWS();
  // Try to rehydrate any in-flight or recently-built deck. Best effort -
  // if the server restarted or the deck expired, we reset cleanly.
  restorePreviousDeck();
}

async function restorePreviousDeck() {
  const savedId = localStorage.getItem(DECK_KEY);
  if (!savedId) return;
  try {
    const resp = await fetch(`/api/deck/${encodeURIComponent(savedId)}`, {
      headers: { authorization: `Bearer ${state.token}` },
    });
    if (resp.status === 404) {
      // Server doesn't know the deck - likely a restart wiped the
      // in-memory registry. Drop the stale id silently.
      localStorage.removeItem(DECK_KEY);
      return;
    }
    if (!resp.ok) throw new Error(`${resp.status} ${resp.statusText}`);
    const deck = await resp.json();
    rehydrateDeck(deck);
    appendChat(
      "system",
      `restored deck ${savedId} · ${deck.slides.length} of ${deck.storyline.length || deck.slides.length} slides`,
    );
  } catch (err) {
    appendChat("system", `restore skipped: ${err.message}`);
  }
}

function rehydrateDeck(deck) {
  state.deckId = deck.deck_id;
  state.theme = deck.theme || "corporate";
  $("theme-select").value = state.theme;
  state.storyline = deck.storyline || [];
  state.slides.clear();
  $("storyline-list").innerHTML = "";
  $("slide-grid").innerHTML = "";
  $("empty-state").classList.add("hidden");

  // Storyline card if we have one.
  if (state.storyline.length > 0) {
    renderStoryline(state.storyline);
  }

  if (deck.slides.length > 0) {
    $("grid-card").classList.remove("hidden");
    for (const s of deck.slides) {
      state.slides.set(s.slide_id, {
        index: s.index, title: s.title, layout: s.layout,
        previewUrl: s.preview_ready
          ? `/api/deck/${deck.deck_id}/preview/${s.slide_id}.png?token=${encodeURIComponent(state.token)}`
          : null,
      });
      const tile = document.createElement("div");
      tile.className = "slide-tile";
      tile.dataset.slideId = s.slide_id;
      tile.dataset.index = String(s.index);
      tile.innerHTML = `
        <div class="thumb-wrap"><span>rendered</span></div>
        <div class="tile-meta">
          <span class="tile-num">${s.index + 1}</span>
          <span class="layout-tag"></span>
        </div>
        <div class="tile-title"></div>`;
      tile.querySelector(".layout-tag").textContent = s.layout || "";
      tile.querySelector(".tile-title").textContent = s.title || "(untitled)";
      tile.onclick = () => selectSlide(s.slide_id);
      $("slide-grid").appendChild(tile);
      addTileControls(tile, s.slide_id);
      const slide = state.slides.get(s.slide_id);
      if (slide.previewUrl) attachPreview(s.slide_id, slide.previewUrl);
    }
    $("grid-meta").textContent = `${deck.slides.length} slide${deck.slides.length === 1 ? "" : "s"}`;
    state.downloadUrl = `/api/deck/${deck.deck_id}/download.pptx?token=${encodeURIComponent(state.token)}`;
    $("btn-download").disabled = false;
    enableReorder(true);
  }

  // Pick a sensible phase. If the storyline is bigger than what's built,
  // we don't know whether a build is still running on the server's worker
  // thread - but the user can hit Approve to continue, or Stop is harmless.
  if (deck.slides.length === 0 && state.storyline.length > 0) {
    setPhase("awaiting_approval");
  } else if (deck.slides.length > 0
              && deck.slides.length < state.storyline.length) {
    // Partial - user can keep going (Approve continues from where we are
    // by re-running build) or download what's there.
    setPhase("cancelled");
  } else {
    setPhase("done");
  }
  setStatus("restored", "ok");
}

function setPhase(phase) {
  state.phase = phase;
  // Send/Stop button swap.
  const sending = phase === "proposing" || phase === "building";
  $("btn-send").classList.toggle("hidden", sending);
  $("btn-stop").classList.toggle("hidden", !(phase === "building"));
  // Storyline approval gate visibility.
  $("storyline-actions").classList.toggle(
    "hidden", phase !== "awaiting_approval"
  );
  // Status hint in chat input footer.
  if (phase === "idle") $("chat-mode").textContent = state.selectedSlideId ? "edit mode" : "draft mode";
  else if (phase === "proposing") $("chat-mode").textContent = "proposing storyline…";
  else if (phase === "awaiting_approval") $("chat-mode").textContent = "approve or refine";
  else if (phase === "building") $("chat-mode").textContent = "building slides…";
  else if (phase === "done") $("chat-mode").textContent = "done · click a slide to edit";
  else if (phase === "cancelled") $("chat-mode").textContent = "cancelled · " + state.slides.size + " slides kept";
}

function promptForToken() {
  setStatus("token required", "err");
  const t = prompt(
    "Bearer token (printed when you ran `ppt-craft serve`)?\n"
    + "Or restart the server with `--token <choice>`."
  );
  if (!t) return;
  state.token = t.trim();
  localStorage.setItem(TOKEN_KEY, state.token);
  bootstrap();
}

function setStatus(text, kind) {
  $("status-text").textContent = text;
  $("status-dot").className = `dot ${kind || ""}`;
}

// ── WebSocket ─────────────────────────────────────────────────────

function connectWS() {
  const proto = location.protocol === "https:" ? "wss:" : "ws:";
  const url = `${proto}//${location.host}/api/ws/${SESSION_ID}?token=${encodeURIComponent(state.token)}`;
  state.ws = new WebSocket(url);
  state.ws.onopen = () => {
    setStatus("ready", "ok");
    appendChat("system", "ws: connected");
  };
  state.ws.onclose = (ev) => {
    setStatus(`disconnected (${ev.code})`, "err");
    if (ev.code === 4401) {
      // Token rejected (e.g. server token rotated). Drop it and re-prompt.
      localStorage.removeItem(TOKEN_KEY);
      state.token = "";
      appendChat("system", "token rejected - paste the new one (or reopen the printed link)");
      promptForToken();
      return;
    }
    appendChat("system", `ws closed (${ev.code}); refresh to reconnect`);
  };
  state.ws.onerror = () => setStatus("ws error", "err");
  state.ws.onmessage = onWsMessage;
}

async function onWsMessage(ev) {
  let msg;
  try { msg = JSON.parse(ev.data); } catch { return; }
  switch (msg.kind) {
    case "hello":
      return;
    case "deck_open":
      state.deckId = msg.deck_id;
      localStorage.setItem(DECK_KEY, msg.deck_id);
      enableReorder(false);
      state.slides.clear();
      state.selectedSlideId = null;
      $("slide-grid").innerHTML = "";
      $("storyline-list").innerHTML = "";
      $("storyline-card").classList.add("hidden");
      $("grid-card").classList.add("hidden");
      $("zoom-card").classList.add("hidden");
      $("empty-state").classList.add("hidden");
      $("btn-download").disabled = true;
      setPhase("proposing");
      return;
    case "model_resolved":
      appendChat("system", `qwen: ${msg.model_id}`);
      return;
    case "log":
      appendChat("system", msg.text);
      return;
    case "token":
      appendToken(msg.text);
      return;
    case "busy":
      appendChat("system", `busy - a ${msg.stage} is already running; Stop it first`);
      return;
    case "deck_reordered":
      reindexTilesFromOrder(msg.slide_ids);
      return;
    case "slide_archived":
      removeArchivedTile(msg.slide_id);
      return;
    case "storyline_ready":
      endStream();
      state.storyline = msg.storyline;
      renderStoryline(msg.storyline);
      if (msg.auto_build) {
        appendChat(
          "assistant",
          `Storyline (${msg.storyline.length} slides) - building straight away.`,
        );
        $("grid-card").classList.remove("hidden");
        $("grid-meta").textContent = `0 / ${msg.storyline.length} built`;
        msg.storyline.forEach((entry, i) => addPlaceholderTile(i, entry));
        setPhase("building");
      } else {
        appendChat(
          "assistant",
          `Here's the storyline - ${msg.storyline.length} slide${msg.storyline.length === 1 ? "" : "s"}. ` +
            `Approve to build, or tell me what to change first.`,
        );
        setPhase("awaiting_approval");
      }
      return;
    case "slide_ready": {
      // Promote the placeholder to a real tile (mode=insert) or replace
      // the existing tile (mode=replace).
      endStream();
      promoteTile(msg);
      updateBuildProgress();
      return;
    }
    case "preview_ready":
      attachPreview(msg.slide_id, msg.preview_url);
      return;
    case "deck_ready":
      endStream();
      state.downloadUrl = msg.download_url;
      $("btn-download").disabled = false;
      $("grid-meta").textContent = `${msg.slides_built} slides built · drag to reorder · ready to download`;
      enableReorder(true);
      setStatus(`done · ${msg.slides_built} slides`, "ok");
      setPhase("done");
      appendChat(
        "assistant",
        `Built ${msg.slides_built} slides. Click *Download .pptx*, or click ` +
          `any slide and tell me how to change it.`,
      );
      return;
    case "deck_cancelled":
      endStream();
      enableReorder(true);
      state.downloadUrl = msg.download_url;
      $("btn-download").disabled = msg.slides_built === 0;
      $("grid-meta").textContent = `cancelled · ${msg.slides_built} slides kept`;
      setStatus(`cancelled · ${msg.slides_built} slides`, "ok");
      setPhase("cancelled");
      appendChat(
        "assistant",
        `Stopped after ${msg.slides_built} slide${msg.slides_built === 1 ? "" : "s"}. ` +
          `${msg.slides_built ? "You can still download what's built, or click any slide to edit it." : ""}`.trim(),
      );
      return;
    case "cancel_ack":
      appendChat("system", `cancel acknowledged - finishing current slide then stopping`);
      return;
    case "error":
      endStream();
      appendChat("error", `[${msg.stage}] ${msg.message}`);
      setStatus(`error: ${msg.stage}`, "err");
      if (state.phase !== "idle") setPhase("idle");
      return;
  }
}

// ── Chat ──────────────────────────────────────────────────────────

function appendChat(role, body) {
  const el = document.createElement("div");
  el.className = `msg msg-${role}`;
  el.textContent = body;
  $("transcript").appendChild(el);
  el.scrollIntoView({ block: "nearest" });
}

// Live token-drafting bubble, reset on each terminal event.
let streamEl = null;
function appendToken(text) {
  if (!streamEl) {
    streamEl = document.createElement("div");
    streamEl.className = "msg msg-assistant streaming";
    $("transcript").appendChild(streamEl);
  }
  streamEl.textContent += text;
  streamEl.scrollIntoView({ block: "nearest" });
}
function endStream() {
  streamEl = null;
}

$("chat-form").addEventListener("submit", (ev) => {
  ev.preventDefault();
  const text = $("chat-text").value.trim();
  if (!text) return;
  appendChat("user", text);
  $("chat-text").value = "";

  if (!state.ws || state.ws.readyState !== WebSocket.OPEN) {
    appendChat("error", "websocket not connected - refresh the page");
    return;
  }

  if (state.phase === "building" || state.phase === "proposing") {
    appendChat("system", "busy - Stop first, then send.");
    return;
  }

  // Edit-mode: a slide is selected, deck is built or part-built.
  if (state.selectedSlideId && state.deckId) {
    state.ws.send(JSON.stringify({
      kind: "edit_slide",
      deck_id: state.deckId,
      target_slide_id: state.selectedSlideId,
      intent: text,
      theme: state.theme,
    }));
    setStatus("editing slide…", "pending");
    appendChat("assistant", `Editing slide *${shortTitle(state.selectedSlideId)}*…`);
    return;
  }

  // Refine-mode: storyline is on screen waiting for approval - re-propose.
  // Or fresh draft: same code path, server creates a new deck_id either way.
  state.theme = $("theme-select").value;
  state.ws.send(JSON.stringify({
    kind: "storyline",
    intent: text,
    theme: state.theme,
    // slide_count omitted - let the model pick from intent.
  }));
  setStatus("proposing storyline…", "pending");
  appendChat(
    "assistant",
    state.phase === "awaiting_approval"
      ? `Re-proposing the storyline with that…`
      : `Proposing a storyline (${state.theme})…`,
  );
});

// Shift+Enter inserts newline; Enter submits.
$("chat-text").addEventListener("keydown", (ev) => {
  if (ev.key === "Enter" && !ev.shiftKey) {
    ev.preventDefault();
    $("chat-form").requestSubmit();
  }
});

// ── Storyline + grid ──────────────────────────────────────────────

function renderStoryline(storyline) {
  const list = $("storyline-list");
  list.innerHTML = "";
  storyline.forEach((entry, i) => {
    const li = document.createElement("li");
    li.innerHTML = `
      <span class="num">${i + 1}</span>
      <span class="title"></span>
      <span class="layout-tag"></span>`;
    li.querySelector(".title").textContent = entry.title || "(untitled)";
    li.querySelector(".layout-tag").textContent = entry.layout || "?";
    list.appendChild(li);
  });
  $("storyline-card").classList.remove("hidden");
  $("storyline-meta").textContent = `${storyline.length} slides`;
}

function addPlaceholderTile(index, entry) {
  const grid = $("slide-grid");
  const tile = document.createElement("div");
  tile.className = "slide-tile building";
  tile.dataset.placeholderIndex = String(index);
  tile.innerHTML = `
    <div class="thumb-wrap"><span>building…</span></div>
    <div class="tile-meta">
      <span class="tile-num">${index + 1}</span>
      <span class="layout-tag"></span>
    </div>
    <div class="tile-title"></div>`;
  tile.querySelector(".layout-tag").textContent = entry.layout || "";
  tile.querySelector(".tile-title").textContent = entry.title || "(untitled)";
  grid.appendChild(tile);
}

function promoteTile(msg) {
  const { slide_id, title, layout, mode, target_slide_id } = msg;

  // Remember slide.
  state.slides.set(slide_id, { index: state.slides.size, title, layout, previewUrl: null });

  let tile;
  if (mode === "replace" && target_slide_id) {
    tile = $("slide-grid").querySelector(`[data-slide-id="${target_slide_id}"]`);
    if (tile) {
      state.slides.delete(target_slide_id);
      state.slides.set(slide_id, { index: parseInt(tile.dataset.index, 10), title, layout, previewUrl: null });
    }
  }
  if (!tile) {
    tile = $("slide-grid").querySelector(`.slide-tile.building`);
  }
  if (!tile) {
    tile = document.createElement("div");
    tile.className = "slide-tile";
    tile.innerHTML = `
      <div class="thumb-wrap"><span>rendered</span></div>
      <div class="tile-meta">
        <span class="tile-num"></span>
        <span class="layout-tag"></span>
      </div>
      <div class="tile-title"></div>`;
    $("slide-grid").appendChild(tile);
  }
  tile.classList.remove("building");
  tile.dataset.slideId = slide_id;
  tile.dataset.index = String(state.slides.get(slide_id).index);
  tile.querySelector(".tile-num").textContent = String(state.slides.get(slide_id).index + 1);
  tile.querySelector(".layout-tag").textContent = layout || "";
  tile.querySelector(".tile-title").textContent = title || "(untitled)";
  tile.onclick = () => selectSlide(slide_id);
  addTileControls(tile, slide_id);
}

function attachPreview(slideId, url) {
  const slide = state.slides.get(slideId);
  if (slide) slide.previewUrl = url;
  const tile = $("slide-grid").querySelector(`[data-slide-id="${slideId}"]`);
  if (!tile) return;
  const wrap = tile.querySelector(".thumb-wrap");
  wrap.innerHTML = "";
  const img = document.createElement("img");
  img.src = url;
  img.alt = slide ? slide.title : slideId;
  wrap.appendChild(img);
  // If this tile is currently selected, refresh the zoom view too.
  if (state.selectedSlideId === slideId) selectSlide(slideId);
}

function selectSlide(slideId) {
  state.selectedSlideId = slideId;
  for (const t of $("slide-grid").querySelectorAll(".slide-tile")) {
    t.classList.toggle("selected", t.dataset.slideId === slideId);
  }
  const slide = state.slides.get(slideId);
  if (slide && slide.previewUrl) {
    $("zoom-img").src = slide.previewUrl;
    $("zoom-caption").textContent =
      `slide ${slide.index + 1} · ${slide.layout} · ${slide.title}`;
    $("zoom-card").classList.remove("hidden");
  }
  $("chat-mode").textContent = "edit mode (selected slide)";
  $("chat-text").placeholder =
    `tell me how to change "${slide?.title || slideId}" - e.g. 'tighten the copy'`;
}

$("btn-clear-selection").addEventListener("click", () => {
  state.selectedSlideId = null;
  for (const t of $("slide-grid").querySelectorAll(".slide-tile")) {
    t.classList.remove("selected");
  }
  $("zoom-card").classList.add("hidden");
  $("chat-mode").textContent = "draft mode";
  $("chat-text").placeholder =
    "ask Claude to build a deck - e.g. '8-slide internal review of GB10 Q2 capacity'";
});

function shortTitle(slideId) {
  return state.slides.get(slideId)?.title || slideId.slice(0, 8);
}

// ── Slide ops: delete (archive) + drag reorder ────────────────────

function addTileControls(tile, slideId) {
  if (!tile.querySelector(".tile-del")) {
    const del = document.createElement("button");
    del.className = "tile-del";
    del.type = "button";
    del.title = "archive this slide (moved to the back, not deleted)";
    del.textContent = "×";
    del.onclick = (ev) => {
      ev.stopPropagation();
      archiveSlide(slideId);
    };
    tile.appendChild(del);
  }
  tile.draggable = state.reorderEnabled === true;
  if (!tile.dataset.dragWired) {
    tile.dataset.dragWired = "1";
    tile.addEventListener("dragstart", onTileDragStart);
    tile.addEventListener("dragover", onTileDragOver);
    tile.addEventListener("drop", (ev) => ev.preventDefault());
    tile.addEventListener("dragend", onTileDragEnd);
  }
}

function archiveSlide(slideId) {
  if (!state.deckId || !state.ws || state.ws.readyState !== WebSocket.OPEN) return;
  if (state.phase === "building" || state.phase === "proposing") {
    appendChat("system", "can't archive while building - Stop first");
    return;
  }
  state.ws.send(JSON.stringify({ kind: "delete_slide", deck_id: state.deckId, slide_id: slideId }));
}

function removeArchivedTile(slideId) {
  const tile = $("slide-grid").querySelector(`[data-slide-id="${slideId}"]`);
  if (tile) tile.remove();
  state.slides.delete(slideId);
  if (state.selectedSlideId === slideId) {
    state.selectedSlideId = null;
    $("zoom-card").classList.add("hidden");
  }
  renumberTiles();
  appendChat("system", "archived a slide (moved to the back of the deck, not deleted)");
}

function renumberTiles() {
  let i = 0;
  for (const t of $("slide-grid").querySelectorAll(".slide-tile")) {
    t.dataset.index = String(i);
    const num = t.querySelector(".tile-num");
    if (num) num.textContent = String(i + 1);
    const sid = t.dataset.slideId;
    if (sid && state.slides.has(sid)) state.slides.get(sid).index = i;
    i++;
  }
}

function enableReorder(on) {
  state.reorderEnabled = on;
  for (const t of $("slide-grid").querySelectorAll(".slide-tile")) {
    t.draggable = on;
  }
}

let dragSrc = null;
function onTileDragStart(ev) {
  if (!state.reorderEnabled) {
    ev.preventDefault();
    return;
  }
  dragSrc = ev.currentTarget;
  dragSrc.classList.add("dragging");
  ev.dataTransfer.effectAllowed = "move";
}
function onTileDragOver(ev) {
  if (!dragSrc) return;
  ev.preventDefault();
  const tgt = ev.currentTarget;
  if (tgt === dragSrc) return;
  const rect = tgt.getBoundingClientRect();
  const before = (ev.clientY - rect.top) < rect.height / 2;
  $("slide-grid").insertBefore(dragSrc, before ? tgt : tgt.nextSibling);
}
function onTileDragEnd() {
  if (dragSrc) dragSrc.classList.remove("dragging");
  dragSrc = null;
  renumberTiles();
  sendReorder();
}

function sendReorder() {
  if (!state.deckId || !state.ws || state.ws.readyState !== WebSocket.OPEN) return;
  const ids = [...$("slide-grid").querySelectorAll(".slide-tile")]
    .map((t) => t.dataset.slideId)
    .filter(Boolean);
  state.ws.send(JSON.stringify({ kind: "reorder", deck_id: state.deckId, slide_ids: ids }));
}

function reindexTilesFromOrder(slideIds) {
  const grid = $("slide-grid");
  for (const sid of slideIds) {
    const tile = grid.querySelector(`[data-slide-id="${sid}"]`);
    if (tile) grid.appendChild(tile);
  }
  renumberTiles();
}

// ── Deck history ─────────────────────────────────────────────────

$("btn-history").addEventListener("click", async () => {
  try {
    const resp = await fetch("/api/decks", { headers: { authorization: `Bearer ${state.token}` } });
    if (!resp.ok) throw new Error(`${resp.status} ${resp.statusText}`);
    const data = await resp.json();
    if (!data.decks.length) {
      appendChat("system", "no decks yet");
      return;
    }
    appendChat("system", "recent decks (click to reopen):");
    for (const d of data.decks) {
      const el = document.createElement("div");
      el.className = "msg msg-system deck-link";
      el.textContent = `• ${d.intent || d.deck_id} · ${d.slides} slide${d.slides === 1 ? "" : "s"} · ${d.theme}`;
      el.onclick = () => reopenDeck(d.deck_id);
      $("transcript").appendChild(el);
      el.scrollIntoView({ block: "nearest" });
    }
  } catch (err) {
    appendChat("error", `history: ${err.message}`);
  }
});

async function reopenDeck(deckId) {
  try {
    const resp = await fetch(`/api/deck/${encodeURIComponent(deckId)}`, {
      headers: { authorization: `Bearer ${state.token}` },
    });
    if (!resp.ok) throw new Error(`${resp.status} ${resp.statusText}`);
    rehydrateDeck(await resp.json());
    localStorage.setItem(DECK_KEY, deckId);
  } catch (err) {
    appendChat("error", `reopen: ${err.message}`);
  }
}

// ── Download ──────────────────────────────────────────────────────

$("btn-download").addEventListener("click", () => {
  if (!state.deckId) return;
  const url = state.downloadUrl
    || `/api/deck/${state.deckId}/download.pptx?token=${encodeURIComponent(state.token)}`;
  // Force download via temporary anchor.
  const a = document.createElement("a");
  a.href = url;
  a.download = `${state.deckId}.pptx`;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
});

// Persist theme picks.
$("theme-select").addEventListener("change", (ev) => {
  state.theme = ev.target.value;
});

// ── Storyline approval / Stop ────────────────────────────────────

$("btn-approve").addEventListener("click", () => {
  if (!state.deckId) return;
  if (!state.ws || state.ws.readyState !== WebSocket.OPEN) {
    appendChat("error", "websocket not connected - refresh");
    return;
  }
  state.ws.send(JSON.stringify({ kind: "build", deck_id: state.deckId }));
  appendChat("user", "(approved storyline)");
  appendChat("assistant", `Building ${state.storyline.length} slide${state.storyline.length === 1 ? "" : "s"}…`);
  // Pre-render placeholder tiles so the user sees progress immediately.
  $("grid-card").classList.remove("hidden");
  $("slide-grid").innerHTML = "";
  state.storyline.forEach((entry, i) => addPlaceholderTile(i, entry));
  $("grid-meta").textContent = `0 / ${state.storyline.length} built`;
  setPhase("building");
  setStatus(`building 0 / ${state.storyline.length}`, "pending");
});

$("btn-refine").addEventListener("click", () => {
  $("chat-text").focus();
  appendChat("system", "tell me how to change the storyline - e.g. 'drop the closing slide' or 'add one for risks'");
});

function resetUiState() {
  state.deckId = null;
  state.storyline = [];
  state.slides.clear();
  state.selectedSlideId = null;
  state.downloadUrl = null;
  localStorage.removeItem(DECK_KEY);
  $("storyline-card").classList.add("hidden");
  $("grid-card").classList.add("hidden");
  $("zoom-card").classList.add("hidden");
  $("empty-state").classList.remove("hidden");
  $("btn-download").disabled = true;
  $("slide-grid").innerHTML = "";
  $("storyline-list").innerHTML = "";
  setStatus("ready", "ok");
  setPhase("idle");
}

$("btn-discard").addEventListener("click", resetUiState);
$("btn-new").addEventListener("click", resetUiState);

$("btn-stop").addEventListener("click", () => {
  if (!state.deckId || !state.ws) return;
  state.ws.send(JSON.stringify({ kind: "cancel", deck_id: state.deckId }));
  appendChat("user", "(Stop)");
  appendChat("system", "cancel sent - current slide will finish then we stop");
  setStatus("cancelling…", "pending");
});

function updateBuildProgress() {
  if (state.phase !== "building") return;
  const built = state.slides.size;
  const total = state.storyline.length || built;
  $("grid-meta").textContent = `${built} / ${total} built`;
  setStatus(`building ${built} / ${total}`, "pending");
}

bootstrap();
