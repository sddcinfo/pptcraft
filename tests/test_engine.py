"""Engine + render tests with mocked Qwen.

Covers the full Phase B path against canned LLM responses so we don't
depend on a live `localhost:8010` to land green.
"""

from __future__ import annotations

import io
import json
from pathlib import Path

from pptx import Presentation

from ppt_craft import engine, prompts
from ppt_craft.qwen import QwenResponse
from ppt_craft.render import render_one_slide_pptx
from ppt_craft.schema import Chart, ChartSeries, Paragraph, Run, Slide, Visual

# ── Render layer (no LLM) ────────────────────────────────────────────


def test_render_title_slide_round_trips(tmp_path):
    slide = Slide(
        id="slide-1",
        layout="title",
        title="Local Claude",
        body=[Paragraph(runs=[Run(text="Q2 capacity review", size_pt=24)])],
    )
    pptx_bytes = render_one_slide_pptx(theme="corporate", slide=slide)
    out = tmp_path / "title.pptx"
    out.write_bytes(pptx_bytes)
    prs = Presentation(out)
    assert len(prs.slides) == 1
    assert prs.slides[0].shapes.title.text == "Local Claude"


def test_render_chart_slide_has_native_chart(tmp_path):
    """Renderer should produce a slide whose chart part has the embedded workbook."""
    import zipfile

    slide = Slide(
        id="slide-c",
        layout="chart",
        title="Throughput",
        visual=Visual(
            kind="chart",
            chart=Chart(
                type="bar",
                categories=["Q1", "Q2", "Q3", "Q4"],
                series=[ChartSeries(name="Tokens", values=[12, 18, 22, 27])],
                title="Quarterly throughput",
            ),
        ),
    )
    pptx_bytes = render_one_slide_pptx(theme="dark-tech", slide=slide)
    out = tmp_path / "chart.pptx"
    out.write_bytes(pptx_bytes)
    with zipfile.ZipFile(out, "r") as zf:
        names = zf.namelist()
    assert any(n.startswith("ppt/charts/") and n.endswith(".xml") and "rels" not in n for n in names)
    assert any(n.startswith("ppt/embeddings/") and n.endswith(".xlsx") for n in names)


# ── Engine - Phase A storyline (mocked Qwen) ────────────────────────


def _mock_chat_factory(canned_responses: list[str]):
    """Returns a chat() replacement that pops responses in order."""
    queue = list(canned_responses)

    def _chat(*, url, model_id=None, system, user, reasoning, max_tokens=None, temperature=0.0, timeout=300):
        if not queue:
            raise AssertionError("mock chat ran out of canned responses")
        return QwenResponse(content=queue.pop(0), latency_ms=1.0, truncated=False, raw={})

    return _chat


def test_storyline_parses_qwen_json(monkeypatch):
    canned = [
        "```json\n"
        + json.dumps(
            [
                {"layout": "title", "title": "GB10 Q2", "summary": "Cover slide"},
                {"layout": "title_content", "title": "Where we are", "summary": "Headline metrics"},
            ]
        )
        + "\n```"
    ]
    monkeypatch.setattr(engine, "chat", _mock_chat_factory(canned))
    monkeypatch.setattr(engine, "resolve_model_id", lambda url: "mock-model")
    out = engine.generate_storyline(
        intent="GB10 Q2 capacity review",
        theme="corporate",
        audience="engineering directors",
        slide_count=2,
        qwen_url="http://mock",
        log=lambda s: None,
    )
    assert isinstance(out, list)
    assert len(out) == 2
    assert out[0]["title"] == "GB10 Q2"


# ── Engine - Phase B build_one_slide (mocked Qwen) ──────────────────


def test_build_one_slide_renders_and_validates(monkeypatch, tmp_path):
    slide_payload = {
        "layout": "title_content",
        "title": "Where we are",
        "body": [
            {"runs": [{"text": "Tokens served: ", "bold": True}, {"text": "31M / week"}], "bullet": True},
            {"runs": [{"text": "Utilisation: 78%"}], "bullet": True},
        ],
        "speaker_notes": "Steady week-on-week growth.",
    }
    canned = [f"```json\n{json.dumps(slide_payload)}\n```"]
    monkeypatch.setattr(engine, "chat", _mock_chat_factory(canned))
    monkeypatch.setattr(engine, "resolve_model_id", lambda url: "mock-model")

    scratch = tmp_path / "scratch"
    scratch.mkdir()
    slide, pptx_bytes, iterations = engine.build_one_slide(
        intent="GB10 Q2 capacity review",
        theme="corporate",
        audience=None,
        storyline_entry={"layout": "title_content", "title": "Where we are", "summary": "Headline metrics"},
        prior_titles=[],
        qwen_url="http://mock",
        scratch=scratch,
        critique=False,
        log=lambda s: None,
    )
    assert slide.title == "Where we are"
    assert len(slide.body) == 2
    assert slide.body[0].runs[0].bold is True
    prs = Presentation(io.BytesIO(pptx_bytes))
    assert len(prs.slides) == 1
    # Iterations recorded latency.
    assert iterations[0].iteration == 1
    assert iterations[0].qwen_latency_ms >= 0


def test_build_one_slide_repairs_on_validation_failure(monkeypatch, tmp_path):
    """First attempt has bare 'Lorem ipsum' (placeholder_residue → blocker?).

    Our placeholder_residue check is severity=major, so the engine should
    re-prompt with the repair user message and accept the fixed payload.
    """
    bad_payload = {
        "layout": "title_content",
        "title": "Bad",
        "body": [{"runs": [{"text": "Lorem ipsum dolor"}]}],
    }
    fixed_payload = {
        "layout": "title_content",
        "title": "Good",
        "body": [{"runs": [{"text": "Throughput up 18% week-on-week"}]}],
    }
    canned = [
        f"```json\n{json.dumps(bad_payload)}\n```",
        f"```json\n{json.dumps(fixed_payload)}\n```",
    ]
    monkeypatch.setattr(engine, "chat", _mock_chat_factory(canned))
    monkeypatch.setattr(engine, "resolve_model_id", lambda url: "mock-model")

    scratch = tmp_path / "scratch"
    scratch.mkdir()
    slide, _bytes, iterations = engine.build_one_slide(
        intent="x",
        theme="corporate",
        audience=None,
        storyline_entry={"layout": "title_content", "title": "x", "summary": "x"},
        prior_titles=[],
        qwen_url="http://mock",
        scratch=scratch,
        critique=False,
        log=lambda s: None,
    )
    assert slide.title == "Good"  # repair succeeded
    assert len(iterations) == 2


def test_run_draft_storyline_only(monkeypatch):
    canned = ["```json\n" + json.dumps([{"layout": "title", "title": "X", "summary": "Y"}]) + "\n```"]
    monkeypatch.setattr(engine, "chat", _mock_chat_factory(canned))
    monkeypatch.setattr(engine, "resolve_model_id", lambda url: "mock-model")
    monkeypatch.setattr(engine, "warmup", lambda url, **kw: "mock-model")
    res = engine.run_draft(
        intent="GB10 demo",
        theme="corporate",
        audience=None,
        slide_count=1,
        storyline_only=True,
        qwen_url="http://mock",
        do_warmup=True,
        log=lambda s: None,
    )
    assert res["ok"] is True
    assert len(res["storyline"]) == 1
    assert "slides_built" not in res  # storyline-only short-circuits


def test_generate_storyline_streams_tokens(monkeypatch):
    """With on_token set, the storyline streams via chat_stream and reassembles."""
    got: list[str] = []
    full = json.dumps([{"layout": "title", "title": "X", "summary": "Y"}])

    def fake_stream(*, url, model_id, system, user, reasoning, on_delta, **kw):
        on_delta(full[:5])
        on_delta(full[5:])
        return QwenResponse(content=full, latency_ms=1.0, truncated=False, raw={})

    monkeypatch.setattr(engine, "chat_stream", fake_stream)
    monkeypatch.setattr(engine, "resolve_model_id", lambda url: "mock-model")
    out = engine.generate_storyline(
        intent="x",
        theme="corporate",
        audience=None,
        slide_count=1,
        qwen_url="http://mock",
        on_token=got.append,
        log=lambda s: None,
    )
    assert out[0]["title"] == "X"
    assert "".join(got) == full  # deltas concatenate to the parseable content


def test_build_one_slide_carries_body_columns_to_render(monkeypatch, tmp_path):
    """A body_columns payload must survive engine -> schema -> render (not dropped)."""
    payload = {
        "layout": "two_column",
        "title": "Risks vs. mitigations",
        "body_columns": [
            [{"runs": [{"text": "Cold-load adds 3 min"}], "bullet": True}],
            [{"runs": [{"text": "Warm pool keeps it resident"}], "bullet": True}],
        ],
    }
    monkeypatch.setattr(engine, "chat", _mock_chat_factory([f"```json\n{json.dumps(payload)}\n```"]))
    monkeypatch.setattr(engine, "resolve_model_id", lambda url: "mock-model")

    scratch = tmp_path / "scratch"
    scratch.mkdir()
    slide, pptx_bytes, _iters = engine.build_one_slide(
        intent="x",
        theme="corporate",
        audience=None,
        storyline_entry={"layout": "two_column", "title": "Risks vs. mitigations", "summary": "x"},
        prior_titles=[],
        qwen_url="http://mock",
        scratch=scratch,
        critique=False,
        log=lambda s: None,
    )
    assert slide.body_columns is not None and len(slide.body_columns) == 2
    prs = Presentation(io.BytesIO(pptx_bytes))
    sld = prs.slides[0]
    texts = {ph.placeholder_format.idx: ph.text_frame.text for ph in sld.placeholders}
    assert "Cold-load" in texts.get(1, "")
    assert "Warm pool" in texts.get(2, "")


def test_critique_triggers_repair(monkeypatch, tmp_path):
    """A geometry-clean slide that the critique flags major should get repaired."""
    weak = {"layout": "title_content", "title": "Vague", "body": [{"runs": [{"text": "We did some things"}]}]}
    strong = {
        "layout": "title_content",
        "title": "Throughput up 18%",
        "body": [{"runs": [{"text": "Tokens served rose 18% week-on-week"}]}],
    }
    critique_major = (
        '```json\n{"issues": [{"severity": "major", "message": "Body is vague", '
        '"suggested_fix": "State a concrete metric"}]}\n```'
    )
    clean = '```json\n{"issues": []}\n```'
    canned = [
        f"```json\n{json.dumps(weak)}\n```",  # iter 1 build (geometry-clean)
        critique_major,  # iter 1 critique → major → repair
        f"```json\n{json.dumps(strong)}\n```",  # iter 2 repair build
        clean,  # iter 2 critique → clean → accept
    ]
    monkeypatch.setattr(engine, "chat", _mock_chat_factory(canned))
    monkeypatch.setattr(engine, "resolve_model_id", lambda url: "mock-model")

    scratch = tmp_path / "scratch"
    scratch.mkdir()
    slide, _bytes, iterations = engine.build_one_slide(
        intent="x",
        theme="corporate",
        audience=None,
        storyline_entry={"layout": "title_content", "title": "x", "summary": "x"},
        prior_titles=[],
        qwen_url="http://mock",
        scratch=scratch,
        log=lambda s: None,
    )
    assert slide.title == "Throughput up 18%"  # critique-driven repair landed
    assert len(iterations) == 2
    assert any(i.code == "content_critique" for i in iterations[0].issues)


def test_run_draft_emits_openable_deck(monkeypatch):
    """Full build path writes a deck.pptx that opens with the built slides."""
    storyline = [
        {"layout": "title", "title": "Cover", "summary": "Cover slide"},
        {"layout": "title_content", "title": "Where we are", "summary": "Headline metrics"},
    ]
    slide_a = {"layout": "title", "title": "Cover", "body": [{"runs": [{"text": "GB10 Q2 capacity review"}]}]}
    slide_b = {
        "layout": "title_content",
        "title": "Where we are",
        "body": [{"runs": [{"text": "Throughput up 18% week-on-week"}], "bullet": True}],
    }
    clean_critique = '```json\n{"issues": []}\n```'
    # Full loop with critique on: storyline, then per slide a (build, critique).
    canned = [
        f"```json\n{json.dumps(storyline)}\n```",
        f"```json\n{json.dumps(slide_a)}\n```",
        clean_critique,
        f"```json\n{json.dumps(slide_b)}\n```",
        clean_critique,
    ]
    monkeypatch.setattr(engine, "chat", _mock_chat_factory(canned))
    monkeypatch.setattr(engine, "resolve_model_id", lambda url: "mock-model")
    monkeypatch.setattr(engine, "warmup", lambda url, **kw: "mock-model")

    res = engine.run_draft(
        intent="GB10 Q2 capacity review",
        theme="corporate",
        audience=None,
        slide_count=2,
        storyline_only=False,
        qwen_url="http://mock",
        do_warmup=True,
        log=lambda s: None,
    )
    assert res["ok"] is True
    assert res["slides_built"] == 2
    deck_path = Path(res["pptx_path"])
    assert deck_path.name == "deck.pptx"
    assert deck_path.exists()
    prs = Presentation(deck_path)
    assert len(prs.slides) == 2
    assert prs.slides[0].shapes.title.text == "Cover"
    assert prs.slides[1].shapes.title.text == "Where we are"


# ── Prompts (byte-stable) ────────────────────────────────────────────


def test_system_prompt_is_byte_stable():
    """Prefix-cache hits depend on byte-identical §A-§D across calls."""
    a = prompts.build_system_prompt()
    b = prompts.build_system_prompt()
    assert a == b


def test_extract_json_handles_fence_and_raw():
    fenced = "```json\n[1, 2, 3]\n```"
    assert prompts.extract_json(fenced) == "[1, 2, 3]"
    assert prompts.extract_json("[1, 2, 3]") == "[1, 2, 3]"
