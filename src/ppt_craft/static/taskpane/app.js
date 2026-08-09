// Taskpane chat + actions. Keeps Office.js out of the chat layer; all
// host I/O goes through window.bridge (officejs-bridge.js).
//
// Chat flow:
// user types → ws.send({kind:"draft", intent, theme, slide_count})
// server streams token deltas → live drafting bubble
// server emits storyline_ready → app shows storyline preview
// server emits slide_ready (one per slide) → bridge.insertOrReplaceSlide
// server emits deck_ready / deck_cancelled → status "done"

const $ = (id) => document.getElementById(id);
const TOKEN_KEY = "sddc-ppt-token";
const SESSION_ID = `sess-${crypto.randomUUID().slice(0, 8)}`;
let ws = null;
let currentTheme = "corporate";
let currentDeckId = null;
let streamEl = null;  // live token-drafting element, reset on each terminal event

let authToken = new URLSearchParams(location.search).get("token")
  || localStorage.getItem(TOKEN_KEY)
  || "";
if (authToken) localStorage.setItem(TOKEN_KEY, authToken);

function setStatus(text, kind /* "ok" | "err" | "pending" */) {
  $("status-text").textContent = text;
  $("status-dot").className = `dot ${kind}`;
}

function appendChat(role, body) {
  const li = document.createElement("div");
  li.className = `msg msg-${role}`;
  li.textContent = body;
  $("transcript").appendChild(li);
  li.scrollIntoView({ block: "nearest" });
}

function appendToken(text) {
  if (!streamEl) {
    streamEl = document.createElement("div");
    streamEl.className = "msg msg-system streaming";
    $("transcript").appendChild(streamEl);
  }
  streamEl.textContent += text;
  streamEl.scrollIntoView({ block: "nearest" });
}

function endStream() {
  streamEl = null;
}

function setBusy(active) {
  $("btn-cancel").hidden = !active;
}

async function api(path, init = {}) {
  const headers = { "content-type": "application/json", ...init.headers };
  if (authToken) headers["authorization"] = `Bearer ${authToken}`;
  const resp = await fetch(path, { ...init, headers });
  if (!resp.ok) {
    throw new Error(`${resp.status} ${resp.statusText}: ${await resp.text()}`);
  }
  return resp.json();
}

async function ensureToken() {
  if (authToken) return;
  const tok = prompt(
    "Bearer token (printed when you ran `sddc ppt serve`)?\n"
    + "Or restart the server with --token <choice>.",
  );
  if (!tok) throw new Error("auth token required");
  authToken = tok.trim();
  localStorage.setItem(TOKEN_KEY, authToken);
}

async function bootstrap() {
  setStatus("loading office.js…", "pending");
  try {
    const info = await window.bridge.ready();
    setStatus(`ready · ${info.platform || info.host}`, "ok");
    $("actions").hidden = false;
    appendChat("system", `host=${info.host} platform=${info.platform || "unknown"}`);
  } catch (err) {
    setStatus(err.message || String(err), "err");
    appendChat("system", `office.js error: ${err.message}`);
    return;
  }

  try {
    await ensureToken();
    await api("/api/session", { method: "POST", body: "{}" });
  } catch (err) {
    setStatus(`backend: ${err.message}`, "err");
    return;
  }

  connectWS();
}

function connectWS() {
  const url = `wss://${location.host}/api/ws/${SESSION_ID}?token=${encodeURIComponent(authToken)}`;
  ws = new WebSocket(url);
  ws.onopen = () => appendChat("system", "ws: connected");
  ws.onclose = () => appendChat("system", "ws: closed (refresh to reconnect)");
  ws.onerror = (ev) => appendChat("system", `ws: error ${ev.message || ""}`);
  ws.onmessage = onWsMessage;
}

async function onWsMessage(ev) {
  let msg;
  try { msg = JSON.parse(ev.data); } catch { return; }
  switch (msg.kind) {
    case "hello":
      // already announced via onopen
      return;
    case "deck_open":
      currentDeckId = msg.deck_id;
      setBusy(true);
      return;
    case "log":
      appendChat("system", msg.text);
      return;
    case "model_resolved":
      appendChat("system", `qwen model: ${msg.model_id}`);
      return;
    case "token":
      appendToken(msg.text);
      return;
    case "storyline_ready": {
      endStream();
      currentDeckId = msg.deck_id;
      const lines = msg.storyline.map((s, i) => `  ${i + 1}. [${s.layout}] ${s.title}`).join("\n");
      appendChat("system", `storyline (${msg.storyline.length} slides):\n${lines}`);
      return;
    }
    case "slide_ready":
      endStream();
      try {
        await window.bridge.insertOrReplaceSlide({
          targetSlideId: msg.target_slide_id || null,
          oneSlidePptxB64: msg.one_slide_pptx_b64,
          mode: msg.mode || "insert",
        });
        appendChat("system", `+ ${msg.title}`);
      } catch (err) {
        appendChat("system", `insert error: ${err.message}`);
      }
      return;
    case "preview_ready": {
      const img = document.createElement("img");
      img.className = "preview-thumb";
      img.alt = "slide preview";
      img.src = msg.preview_url;
      $("transcript").appendChild(img);
      img.scrollIntoView({ block: "nearest" });
      return;
    }
    case "deck_ready":
      endStream();
      setBusy(false);
      appendChat("system", `done - ${msg.slides_built} slides built`);
      setStatus(`done · ${msg.slides_built} slides`, "ok");
      return;
    case "deck_cancelled":
      endStream();
      setBusy(false);
      appendChat("system", `cancelled - ${msg.slides_built} slides kept`);
      setStatus(`cancelled · ${msg.slides_built} slides`, "ok");
      return;
    case "busy":
      appendChat("system", `busy - a ${msg.stage} is already running; cancel it first`);
      return;
    case "error":
      endStream();
      setBusy(false);
      appendChat("system", `error[${msg.stage}]: ${msg.message}`);
      setStatus(`error: ${msg.stage}`, "err");
      return;
  }
}

// ── Action wiring ────────────────────────────────────────────────

$("theme-select").onchange = (ev) => {
  currentTheme = ev.target.value;
  appendChat("system", `theme: ${currentTheme}`);
};

$("btn-cancel").onclick = () => {
  if (ws && ws.readyState === WebSocket.OPEN && currentDeckId) {
    ws.send(JSON.stringify({ kind: "cancel", deck_id: currentDeckId }));
    appendChat("system", "cancel requested…");
  }
};

// Open the assembled deck as a brand-new presentation (download.pptx ->
// base64 -> Office.js createPresentation, with the bridge's size fallback).
$("btn-newdeck").onclick = async () => {
  if (!currentDeckId) {
    appendChat("system", "no deck yet - draft one first");
    return;
  }
  try {
    // Programmatic fetch: auth rides the header like every api() call.
    // Never put the token in the URL - query strings land in access and
    // proxy logs, browser history, and the Referer header.
    const resp = await fetch(`/api/deck/${currentDeckId}/download.pptx`, {
      headers: authToken ? { authorization: `Bearer ${authToken}` } : {},
    });
    if (!resp.ok) throw new Error(`${resp.status} ${resp.statusText}`);
    const buf = await resp.arrayBuffer();
    let binary = "";
    const bytes = new Uint8Array(buf);
    for (let i = 0; i < bytes.length; i++) binary += String.fromCharCode(bytes[i]);
    await window.bridge.openNewFromBase64({ pptxB64: btoa(binary) });
    appendChat("system", "opened deck in a new window");
  } catch (err) {
    appendChat("system", `open error: ${err.message}`);
  }
};

$("btn-list").onclick = async () => {
  try {
    const slides = await window.bridge.listSlides();
    appendChat("system", `slides (${slides.length}):\n` + slides.map(
      (s, i) => `  ${i + 1}. id=${s.id} · ${s.title || "(untitled)"}`,
    ).join("\n"));
  } catch (err) {
    appendChat("system", `list error: ${err.message}`);
  }
};

$("btn-insert-stub").onclick = async () => {
  try {
    const data = await api("/api/deck/demo/edit-slide", {
      method: "POST",
      body: JSON.stringify({
        title: "Hello from local Qwen",
        subtitle: `inserted at ${new Date().toLocaleTimeString()}`,
        mode: "insert",
      }),
    });
    const before = await window.bridge.listSlides();
    await window.bridge.insertOrReplaceSlide({
      targetSlideId: before[before.length - 1]?.id,
      oneSlidePptxB64: data.one_slide_pptx_b64,
      mode: "insert",
    });
    const after = await window.bridge.listSlides();
    appendChat("system", `inserted; ${before.length} → ${after.length} slides`);
  } catch (err) {
    appendChat("system", `insert error: ${err.message}`);
  }
};

$("btn-replace-stub").onclick = async () => {
  try {
    const sel = await window.bridge.getSelectedSlideIds();
    if (sel.length === 0) {
      appendChat("system", "select a slide first");
      return;
    }
    const targetSlideId = sel[0];
    const data = await api(`/api/deck/demo/edit-slide`, {
      method: "POST",
      body: JSON.stringify({
        title: "Replaced by local Qwen",
        subtitle: `was ${targetSlideId}`,
        target_slide_id: targetSlideId,
        mode: "replace",
      }),
    });
    await window.bridge.insertOrReplaceSlide({
      targetSlideId,
      oneSlidePptxB64: data.one_slide_pptx_b64,
      mode: "replace",
    });
    appendChat("system", `replaced ${targetSlideId}`);
  } catch (err) {
    appendChat("system", `replace error: ${err.message}`);
  }
};

$("btn-snapshot-image").onclick = async () => {
  try {
    const sel = await window.bridge.getSelectedSlideIds();
    if (sel.length === 0) {
      appendChat("system", "select a slide first");
      return;
    }
    const b64 = await window.bridge.getSlideImage({ slideId: sel[0] });
    appendChat("system", `image of ${sel[0]} → ${b64.length} chars (base64 PNG)`);
  } catch (err) {
    appendChat("system", `image error: ${err.message}`);
  }
};

$("chat-form").onsubmit = async (ev) => {
  ev.preventDefault();
  const text = $("chat-input").value.trim();
  if (!text) return;
  appendChat("user", text);
  $("chat-input").value = "";
  if (!ws || ws.readyState !== WebSocket.OPEN) {
    appendChat("system", "ws: not connected - refresh");
    return;
  }
  // Heuristic: if the user has a slide selected, treat the message as an
  // edit instruction; otherwise as a deck-level draft brief.
  let selected = [];
  try { selected = await window.bridge.getSelectedSlideIds(); } catch {}
  setBusy(true);
  if (selected.length > 0) {
    const priorSlides = await window.bridge.listSlides().catch(() => []);
    ws.send(JSON.stringify({
      kind: "edit_slide",
      target_slide_id: selected[0],
      intent: text,
      theme: currentTheme,
      prior_titles: priorSlides.map((s) => s.title),
    }));
    setStatus("editing slide…", "pending");
  } else {
    ws.send(JSON.stringify({
      kind: "draft",
      intent: text,
      theme: currentTheme,
      slide_count: 8,
    }));
    setStatus("drafting…", "pending");
  }
};

$("btn-clear").onclick = () => {
  $("transcript").innerHTML = "";
};

bootstrap();
