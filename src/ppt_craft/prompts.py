"""System prompts for the storyline + slide-by-slide build phases.

prose-hygiene: allow  (these prompts name the AI-speak words the model must
avoid, so the prose-hygiene gate must skip this file.)


Layout (mirrors `sddc.blueprint.prompts` for prefix-cache stability):
  §A  OOXML/PowerPoint design quick reference  (~1k tokens, byte-stable)
  §B  Deck/Slide JSON schema                   (byte-stable)
  §C  Hand-curated few-shot examples           (byte-stable)
  §D  Standing instructions                    (byte-stable)
  user prompt = intent + theme + facts (varies per call)

Output extraction is JSON fence: ` ```json … ``` `.
"""

from __future__ import annotations

import json
import re

# ── §A: OOXML / PowerPoint design quick reference ─────────────────────

SECTION_A = """\
You are an expert presentations editor. Your output drives a renderer that
materialises slides into native PowerPoint OOXML (python-pptx + lxml on
ppt/slides/slideN.xml, ppt/charts/chartN.xml, ppt/theme/themeN.xml).

Design rules:
- Every slide should carry a clear single message. Title states it; body
  proves it; visual reinforces it.
- Title 36-44pt, body 14-18pt. Don't suggest sizes outside this range.
- Bullets should be ≤ 8 words; prefer parallel grammatical structure.
- Use a chart whenever the slide compares quantities, shows a trend, or
  partitions a whole. Prefer "bar" for comparisons, "line" for trends,
  "pie/doughnut" for parts of a whole, "area"/"line" for time series.
- Use a table for ≤ 6 rows of categorical data with multiple attributes.
- Layouts: title (cover) | title_content | two_column | chart |
  image_text | table | divider | closing.
- Keep the deck tight - ≤ 12 slides for most decks; cover ≥ 4 distinct
  ideas per deck.

Output JSON only, inside a ```json fenced block. No prose outside the
fence. No comments inside the JSON.
"""

# ── §B: Deck / Slide JSON schema ──────────────────────────────────────

SECTION_B = """\
JSON shapes you must emit:

Storyline (Phase A) - list of slide outlines:
[
  {"layout": "title|title_content|two_column|chart|image_text|table|divider|closing",
   "title": "slide title (≤ 60 chars)",
   "summary": "one-line summary (≤ 100 chars) of what the slide will say"},
  ...
]

Single Slide (Phase B):
{
  "id": "<reuse if provided, else omit>",
  "layout": "<one of the layouts above>",
  "title": "slide title",
  "body": [
    {"runs": [{"text": "...", "bold": false, "italic": false,
                "size_pt": 16, "color_hex": "#RRGGBB"}],
     "bullet": true, "indent": 0}
  ],
  "body_columns": [[<paragraph>, ...], [<paragraph>, ...]],
  "visual": null
   | {"kind": "chart", "chart": {
        "type": "bar|bar_stacked|line|pie|doughnut|scatter|area",
        "categories": ["..."],
        "series": [{"name": "...", "values": [1, 2, 3]}],
        "title": "optional chart title"}}
   | {"kind": "table", "table": {"headers": [...], "rows": [[...], ...]}}
   | {"kind": "icon_grid", "icon_grid": {"items": [{"icon": "1", "label": "..."}]}}
   | {"kind": "diagram", "diagram": {"steps": ["Plan", "Build", "Ship"]}}
   | {"kind": "image", "image_path": "/abs/path/to/img.png"},
  "speaker_notes": "optional speaker notes"
}

Layout-specific shapes:
- For "two_column" use "body_columns" (a left list and a right list of
  paragraphs); omit the flat "body". Use it for risks-vs-mitigations,
  before-vs-after, pros-vs-cons.
- For "image_text" the "body" is the caption beside the picture.
- For "divider"/"closing" send a title only (no body).
- "icon_grid" shows 2 to 6 labelled tiles for a feature set or pillars.
- "diagram" shows an ordered left-to-right process flow ("steps").

Critique (Phase B repair):
{
  "issues": [
    {"severity": "info|minor|major|blocker",
     "message": "...",
     "suggested_fix": "..."}
  ]
}
"""

# ── §C: Few-shot examples (byte-stable) ───────────────────────────────

_FEW_SHOT_STORYLINE = [
    {"layout": "title", "title": "GB10 Q2 Capacity Review", "summary": "Cover slide naming the audience and date"},
    {
        "layout": "title_content",
        "title": "Where we are",
        "summary": "Headline metrics: utilisation, throughput, queue depth",
    },
    {"layout": "chart", "title": "Throughput by week", "summary": "Line chart of weekly inference tokens served"},
    {
        "layout": "two_column",
        "title": "Risks vs. mitigations",
        "summary": "Left: top 3 risks; right: planned mitigations",
    },
    {"layout": "closing", "title": "Asks", "summary": "Three concrete decisions we need from this room"},
]

_FEW_SHOT_SLIDE = {
    "layout": "chart",
    "title": "Throughput by week",
    "body": [
        {"runs": [{"text": "Weekly tokens served, last 8 weeks.", "size_pt": 16}]},
    ],
    "visual": {
        "kind": "chart",
        "chart": {
            "type": "line",
            "categories": ["W1", "W2", "W3", "W4", "W5", "W6", "W7", "W8"],
            "series": [{"name": "Tokens (M)", "values": [12, 15, 18, 17, 21, 24, 27, 31]}],
            "title": "Tokens served / week",
        },
    },
    "speaker_notes": "Steady growth - line steepens from W5 once the new scheduler landed.",
}

_FEW_SHOT_TWO_COLUMN = {
    "layout": "two_column",
    "title": "Risks vs. mitigations",
    "body_columns": [
        [
            {"runs": [{"text": "Cold-load adds 3 min", "bold": True}], "bullet": True},
            {"runs": [{"text": "Single 35B instance is a SPOF"}], "bullet": True},
        ],
        [
            {"runs": [{"text": "Warm pool keeps it resident", "bold": True}], "bullet": True},
            {"runs": [{"text": "Circuit-breaker fails over fast"}], "bullet": True},
        ],
    ],
}

_FEW_SHOT_ICON_GRID = {
    "layout": "title_content",
    "title": "What ships today",
    "visual": {
        "kind": "icon_grid",
        "icon_grid": {
            "items": [
                {"icon": "1", "label": "Local Qwen backend"},
                {"icon": "2", "label": "Three baked themes"},
                {"icon": "3", "label": "Live slide previews"},
                {"icon": "4", "label": "One-click download"},
            ]
        },
    },
}

_FEW_SHOT_DIAGRAM = {
    "layout": "title_content",
    "title": "Build pipeline",
    "visual": {"kind": "diagram", "diagram": {"steps": ["Storyline", "Draft", "Validate", "Assemble"]}},
}

SECTION_C = (
    "Examples (storyline):\n"
    + "```json\n"
    + json.dumps(_FEW_SHOT_STORYLINE, indent=2)
    + "\n```\n\n"
    + "Examples (single slide):\n"
    + "```json\n"
    + json.dumps(_FEW_SHOT_SLIDE, indent=2)
    + "\n```\n\n"
    + "Example (two_column - use body_columns):\n"
    + "```json\n"
    + json.dumps(_FEW_SHOT_TWO_COLUMN, indent=2)
    + "\n```\n\n"
    + "Example (icon_grid):\n"
    + "```json\n"
    + json.dumps(_FEW_SHOT_ICON_GRID, indent=2)
    + "\n```\n\n"
    + "Example (diagram):\n"
    + "```json\n"
    + json.dumps(_FEW_SHOT_DIAGRAM, indent=2)
    + "\n```\n"
)

# ── §D: Standing instructions ─────────────────────────────────────────

SECTION_D = """\
Standing instructions (do not deviate):
- Locale: en-GB. Use British spelling (organise / colour / programme /
  centre / analyse). Never use American forms.
- Tone: practitioner-grade. No fluff, no marketing prose, no exclamation
  marks. Concrete nouns and verbs.
- Never delete a slide. If a slide must be removed, mark it for archival
  via the `archived` array - the renderer will move it to the back of
  the deck with a "// archived" divider.
- Numbers: prefer absolute values + a comparison ("up 18% week-on-week")
  over either alone. Round to 2 sig figs unless precision matters.
- Avoid "leverage", "synergy", "robust", "best-in-class", and any
  consultantese.
"""


def build_system_prompt() -> str:
    """Concatenate §A-§D in stable order - byte-identical across calls."""
    return "\n\n".join([SECTION_A, SECTION_B, SECTION_C, SECTION_D])


def build_storyline_user_prompt(
    *, intent: str, theme: str, audience: str | None, slide_count: int | None = None
) -> str:
    """Build the Phase A user prompt.

    `slide_count` is now optional - if omitted, the model picks the
    count it thinks fits the intent. If the user said "1 slide" or
    "5-slide pitch" in the intent, the model honours that.
    """
    parts = [
        f"Intent: {intent}",
        f"Theme: {theme}",
    ]
    if audience:
        parts.append(f"Audience: {audience}")
    if slide_count is not None:
        parts.append(f"Slide count target: {slide_count} (±1 OK if it tightens the deck)")
    else:
        parts.append(
            "Slide count: pick what fits the intent. Use 1 slide if the "
            "user asked for 'a slide'. Use 3-5 for a quick brief. Use "
            "8-12 for a full deck. Honour any explicit count in the "
            "intent verbatim."
        )
    parts.append("\nReturn ONLY the storyline JSON (Phase A).")
    return "\n".join(parts)


def build_slide_user_prompt(
    *, intent: str, theme: str, audience: str | None, storyline_entry: dict, prior_titles: list[str]
) -> str:
    parts = [
        f"Deck intent: {intent}",
        f"Theme: {theme}",
    ]
    if audience:
        parts.append(f"Audience: {audience}")
    if prior_titles:
        parts.append(
            "Slides already in the deck (do not repeat their content):\n" + "\n".join(f"  - {t}" for t in prior_titles)
        )
    parts.append(
        "Now generate ONE slide JSON for this storyline entry:\n"
        + json.dumps(storyline_entry, indent=2)
        + "\n\nReturn ONLY the single-slide JSON (Phase B)."
    )
    return "\n".join(parts)


def build_repair_user_prompt(*, slide_json: str, errors: list[dict]) -> str:
    return (
        "The following slide JSON failed validation. Fix it and return the "
        "corrected single-slide JSON only.\n\n"
        f"Original JSON:\n```json\n{slide_json}\n```\n\n"
        f"Validation errors:\n```json\n{json.dumps(errors, indent=2)}\n```"
    )


def build_critique_user_prompt(*, slide_json: str) -> str:
    return (
        "Critique this slide. Return JSON only, in the Critique shape from "
        "§B. Do not exceed 4 issues; pick the worst.\n\n"
        f"Slide:\n```json\n{slide_json}\n```"
    )


def build_explain_user_prompt(*, slides_summary: str) -> str:
    return (
        "Summarise this presentation in plain English (≤ 6 sentences). "
        "Use British spelling. No bullet points.\n\n"
        f"Slides:\n{slides_summary}"
    )


# ── Output extraction ────────────────────────────────────────────────

_FENCE_RE = re.compile(r"```(?:json)?\s*\n(.+?)\n```", re.DOTALL)


def extract_json(text: str) -> str:
    """Extract the JSON inside the first ```json fence; or return raw."""
    m = _FENCE_RE.search(text)
    return m.group(1).strip() if m else text.strip()
