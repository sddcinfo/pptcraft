"""Orchestrator: storyline + slide-by-slide draft / edit / repair loop.

Iteration/circuit-breaker discipline with prompt scaffolding tuned for
prefix-cache hits.

Phase A: Qwen returns slide outlines (storyline) → user approves.
Phase B: per slide, Qwen returns single-slide JSON → renderer materialises
         → validator runs → repair loop on failure → emit `slide_ready`.

The standalone `run_draft()` runs the full loop synchronously for the CLI
smoke path. The WebSocket-streamed variant lives in `server_ws.py` and reuses
the same building blocks here. Pass `on_token` to stream the first generation
of the storyline and each slide token-by-token.
"""

from __future__ import annotations

import dataclasses
import json
import logging
import time
from collections.abc import Callable
from pathlib import Path
from typing import Any

from ppt_craft import prompts
from ppt_craft.ooxml import validate as validate_mod
from ppt_craft.qwen import DEFAULT_URL, QwenError, chat, chat_stream, resolve_model_id, warmup
from ppt_craft.render import render_one_slide_pptx
from ppt_craft.schema import Deck, Slide, deck_to_dict, new_deck_id, new_slide_id

logger = logging.getLogger(__name__)

DRAFTS_ROOT = Path.home() / ".local" / "share" / "ppt-craft" / "decks"
PER_SLIDE_MAX_ITERS = 3
DECK_WALL_CLOCK_S = 1200
CONSEC_5XX_LIMIT = 3


@dataclasses.dataclass
class IterResult:
    iteration: int
    slide_id: str | None  # None for storyline iter
    qwen_latency_ms: float
    reasoning: bool
    truncated: bool
    issues: list[validate_mod.ValidationIssue]


def _slugify(s: str, max_len: int = 32) -> str:
    import re

    out = re.sub(r"[^a-z0-9]+", "-", s.lower()).strip("-")
    return out[:max_len] or "deck"


def _deck_dir(intent: str) -> Path:
    ts = time.strftime("%Y%m%d-%H%M%S")
    d = DRAFTS_ROOT / f"{_slugify(intent)}-{ts}"
    d.mkdir(parents=True, exist_ok=True)
    d.chmod(0o700)
    return d


def _write_iter_log(out_dir: Path, kind: str, iteration: int, payload: dict) -> None:
    iter_path = out_dir / f"{kind}-iter-{iteration}.json"
    iter_path.write_text(json.dumps(payload, indent=2, ensure_ascii=False))
    iter_path.chmod(0o600)


def _generate(
    *,
    url: str,
    model_id: str | None,
    system: str,
    user: str,
    reasoning: bool,
    on_token: Callable[[str], None] | None,
):
    """Stream when a token sink is provided, else one blocking call."""
    if on_token is not None:
        return chat_stream(url=url, model_id=model_id, system=system, user=user, reasoning=reasoning, on_delta=on_token)
    return chat(url=url, model_id=model_id, system=system, user=user, reasoning=reasoning)


def _validate_one_slide_pptx(pptx_bytes: bytes, scratch: Path) -> list[validate_mod.ValidationIssue]:
    """Persist to scratch and run the validator (validator reads from disk)."""
    tmp = scratch / "scratch.pptx"
    tmp.write_bytes(pptx_bytes)
    return validate_mod.validate_pptx(tmp)


def _critique_slide(
    *,
    slide_json: str,
    slide_id: str,
    system: str,
    model_id: str | None,
    qwen_url: str,
    log: Callable[[str], None],
) -> list[validate_mod.ValidationIssue]:
    """LLM content critique - the quality pass the deterministic validators can't do.

    Returns the critique's issues as `ValidationIssue`s (severity preserved) so
    they merge into the existing repair path. Best-effort: any transport or
    parse failure yields no issues and never blocks the build. Reasoning is OFF
    (the model is judging finished text, not composing it).
    """
    user = prompts.build_critique_user_prompt(slide_json=slide_json)
    try:
        resp = chat(url=qwen_url, model_id=model_id, system=system, user=user, reasoning=False)
        parsed = json.loads(prompts.extract_json(resp.content))
    except (QwenError, json.JSONDecodeError) as exc:
        log(f"[engine] critique skipped (transport/parse error: {exc})")
        return []
    raw_issues = parsed.get("issues", []) if isinstance(parsed, dict) else []
    out: list[validate_mod.ValidationIssue] = []
    for entry in raw_issues[:4]:  # §B caps the critique at 4 issues
        if not isinstance(entry, dict):
            continue
        sev = entry.get("severity", "minor")
        if sev not in ("info", "minor", "major", "blocker"):
            sev = "minor"
        out.append(
            validate_mod.ValidationIssue(
                code="content_critique",
                slide_id=slide_id,
                shape_id=None,
                message=entry.get("message", ""),
                fix_hint=entry.get("suggested_fix"),
                severity=sev,
            )
        )
    return out


# ── Phase A: storyline ─────────────────────────────────────────────


def generate_storyline(
    *,
    intent: str,
    theme: str,
    audience: str | None,
    slide_count: int | None = None,
    qwen_url: str = DEFAULT_URL,
    model_id: str | None = None,
    reasoning: bool = True,
    on_token: Callable[[str], None] | None = None,
    log: Callable[[str], None] = logger.info,
) -> list[dict]:
    """Phase A. Returns list of `{layout, title, summary}`.

    `slide_count` is optional. When None, the model picks based on the
    intent (honouring explicit counts in the user's natural-language
    brief like "1-slide …" or "10-slide …"). When `on_token` is set the
    answer streams token-by-token to it. `reasoning` toggles thinking mode.
    """
    if model_id is None:
        model_id = resolve_model_id(qwen_url)
    system = prompts.build_system_prompt()
    user = prompts.build_storyline_user_prompt(
        intent=intent,
        theme=theme,
        audience=audience,
        slide_count=slide_count,
    )
    log(f"[engine] storyline → Qwen reasoning={'ON' if reasoning else 'OFF'} model={model_id}")
    resp = _generate(url=qwen_url, model_id=model_id, system=system, user=user, reasoning=reasoning, on_token=on_token)
    raw_json = prompts.extract_json(resp.content)
    storyline = json.loads(raw_json)
    if not isinstance(storyline, list):
        raise QwenError("storyline did not parse as a JSON array")
    return storyline


# ── Phase B: per-slide build (with repair) ────────────────────────


def build_one_slide(
    *,
    intent: str,
    theme: str,
    audience: str | None,
    storyline_entry: dict,
    prior_titles: list[str],
    qwen_url: str = DEFAULT_URL,
    model_id: str | None = None,
    scratch: Path,
    critique: bool = True,
    reasoning: bool = True,
    on_token: Callable[[str], None] | None = None,
    log: Callable[[str], None] = logger.info,
) -> tuple[Slide, bytes, list[IterResult]]:
    """Generate one Slide JSON + render to one-slide PPTX bytes. Repair on validate failure.

    Returns `(slide, one_slide_pptx_bytes, iterations)`. Raises QwenError on
    repeated 5xx or definitive failure.
    """
    if model_id is None:
        model_id = resolve_model_id(qwen_url)
    system = prompts.build_system_prompt()
    iterations: list[IterResult] = []
    last_slide_json: str | None = None
    last_issues: list[validate_mod.ValidationIssue] = []

    for it in range(1, PER_SLIDE_MAX_ITERS + 1):
        iter_reasoning = reasoning if it == 1 else False  # repairs always OFF (faster)
        if it == 1:
            user = prompts.build_slide_user_prompt(
                intent=intent,
                theme=theme,
                audience=audience,
                storyline_entry=storyline_entry,
                prior_titles=prior_titles,
            )
        else:
            user = prompts.build_repair_user_prompt(
                slide_json=last_slide_json or "{}",
                errors=[{"code": i.code, "message": i.message, "fix_hint": i.fix_hint} for i in last_issues],
            )

        log(f"[engine] slide '{storyline_entry.get('title', '?')}' iter={it} reasoning={iter_reasoning}")
        # Stream only the first attempt; repairs stay blocking (short + faster).
        resp = _generate(
            url=qwen_url,
            model_id=model_id,
            system=system,
            user=user,
            reasoning=iter_reasoning,
            on_token=on_token if it == 1 else None,
        )
        raw = prompts.extract_json(resp.content)
        last_slide_json = raw

        from ppt_craft.schema import _coerce_slide

        slide_dict = json.loads(raw)
        # Apply storyline defaults, then coerce the whole dict so every schema
        # field (incl. body_columns / diagram) survives into the renderer
        # rather than being re-listed by hand here.
        slide_dict.setdefault("id", new_slide_id())
        slide_dict.setdefault("layout", storyline_entry.get("layout", "title_content"))
        slide_dict.setdefault("title", storyline_entry.get("title", ""))
        slide = _coerce_slide(slide_dict)

        pptx_bytes = render_one_slide_pptx(theme=theme, slide=slide)
        last_issues = _validate_one_slide_pptx(pptx_bytes, scratch)

        # Content critique runs only once geometry/contrast is already clean -
        # critiquing a slide we must re-render anyway just burns a Qwen call.
        det_blockers = [i for i in last_issues if i.severity in ("major", "blocker")]
        if critique and not det_blockers:
            crit = _critique_slide(
                slide_json=raw,
                slide_id=slide.id,
                system=system,
                model_id=model_id,
                qwen_url=qwen_url,
                log=log,
            )
            if crit:
                log(f"[engine] slide '{slide.title}' iter={it} critique raised {len(crit)} issue(s)")
            last_issues = last_issues + crit

        iter_result = IterResult(
            iteration=it,
            slide_id=slide.id,
            qwen_latency_ms=resp.latency_ms,
            reasoning=iter_reasoning,
            truncated=resp.truncated,
            issues=last_issues,
        )
        iterations.append(iter_result)

        # Accept if no major/blocker issues remain.
        blockers = [i for i in last_issues if i.severity in ("major", "blocker")]
        if not blockers:
            return slide, pptx_bytes, iterations
        log(f"[engine] slide '{slide.title}' iter={it} found {len(blockers)} blocker(s) → repair")

    return slide, pptx_bytes, iterations  # return last attempt even if dirty


# ── Top-level orchestrator (CLI + standalone smoke) ───────────────


def run_draft(
    *,
    intent: str,
    theme: str,
    audience: str | None,
    slide_count: int,
    storyline_only: bool,
    qwen_url: str = DEFAULT_URL,
    do_warmup: bool = True,
    reasoning: bool = True,
    on_token: Callable[[str], None] | None = None,
    log: Callable[[str], None] = print,
) -> dict[str, Any]:
    """Synchronous full-deck build. Returns summary dict for the CLI/JSON output.

    When `on_token` is set the first generation of the storyline and each slide
    streams token-by-token to it.
    """
    started = time.monotonic()
    out_dir = _deck_dir(intent)
    transcript = out_dir / "transcript.ndjson"
    transcript.touch()
    transcript.chmod(0o600)
    (out_dir / "intent.txt").write_text(intent)

    if do_warmup:
        log(f"[engine] warming up local Qwen at {qwen_url} (3+ min cold-load possible)...")
        try:
            model_id = warmup(qwen_url)
        except QwenError as e:
            return {"deck_id": "", "ok": False, "error": str(e)}
    else:
        model_id = None

    # Phase A
    storyline = generate_storyline(
        intent=intent,
        theme=theme,
        audience=audience,
        slide_count=slide_count,
        qwen_url=qwen_url,
        model_id=model_id,
        reasoning=reasoning,
        on_token=on_token,
        log=log,
    )
    _write_iter_log(
        out_dir, "storyline", 1, {"storyline": storyline, "elapsed_s": round(time.monotonic() - started, 2)}
    )

    deck = Deck(id=new_deck_id(), theme=theme, title=intent[:80], slides=[], audience=audience, locale="en-GB")
    summary: dict[str, Any] = {
        "deck_id": deck.id,
        "ok": True,
        "out_dir": str(out_dir),
        "storyline": storyline,
    }

    if storyline_only:
        log(f"[engine] storyline complete ({len(storyline)} slides). Exiting per --storyline-only.")
        return summary

    # Phase B
    scratch = out_dir / "scratch"
    scratch.mkdir(exist_ok=True)
    consec_5xx = 0
    for i, entry in enumerate(storyline):
        if (time.monotonic() - started) > DECK_WALL_CLOCK_S:
            log(f"[engine] wall-clock {DECK_WALL_CLOCK_S}s exceeded - stopping early")
            break
        try:
            slide, pptx_bytes, _iters = build_one_slide(
                intent=intent,
                theme=theme,
                audience=audience,
                storyline_entry=entry,
                prior_titles=[s.title for s in deck.slides],
                qwen_url=qwen_url,
                model_id=model_id,
                scratch=scratch,
                reasoning=reasoning,
                on_token=on_token,
                log=log,
            )
        except QwenError as e:
            log(f"[engine] Qwen error on slide {i + 1}: {e}")
            consec_5xx += 1
            if consec_5xx >= CONSEC_5XX_LIMIT:
                log(f"[engine] {CONSEC_5XX_LIMIT} consecutive Qwen errors - circuit break")
                summary["ok"] = False
                summary["error"] = f"qwen circuit-breaker after {consec_5xx} errors"
                break
            continue

        consec_5xx = 0
        deck.slides.append(slide)
        slide_pptx_path = scratch / f"slide-{i + 1:03d}.pptx"
        slide_pptx_path.write_bytes(pptx_bytes)

    # Persist deck.json.
    (out_dir / "deck.json").write_text(json.dumps(deck_to_dict(deck), indent=2, ensure_ascii=False))
    summary["slides_built"] = len(deck.slides)
    summary["wall_clock_s"] = round(time.monotonic() - started, 2)

    # Flatten the per-slide schemas into one openable presentation - same
    # assembler the server's /download.pptx route uses.
    from ppt_craft.assemble import assemble_slides_pptx

    deck_path = out_dir / "deck.pptx"
    deck_path.write_bytes(assemble_slides_pptx(theme, deck.slides))
    deck_path.chmod(0o600)
    summary["pptx_path"] = str(deck_path)
    return summary


# ── Plain-English summary (Qwen reasoning OFF) ────────────────────


def explain_deck(pptx_path: Path, *, qwen_url: str = DEFAULT_URL) -> str:
    """Returns a 6-sentence plain-English summary."""
    from lxml import etree

    from ppt_craft.ooxml.unpack import enumerate_parts, load

    pkg = load(pptx_path)
    a_ns = "http://schemas.openxmlformats.org/drawingml/2006/main"
    summaries: list[str] = []
    for i, slide_path in enumerate(enumerate_parts(pkg).slides, 1):
        root = etree.fromstring(pkg.parts[slide_path])
        text = " ".join((t.text or "").strip() for t in root.iter(f"{{{a_ns}}}t") if (t.text or "").strip())
        summaries.append(f"Slide {i}: {text[:200]}")
    body = "\n".join(summaries)

    system = prompts.build_system_prompt()
    user = prompts.build_explain_user_prompt(slides_summary=body)
    resp = chat(url=qwen_url, system=system, user=user, reasoning=False)
    return resp.content
