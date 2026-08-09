"""Deck/Slide JSON schema - the canonical intermediate representation.

Qwen emits this; render.py materialises it into a `.pptx`.
Pinpoint edits patch a single Slide entry, leaving others untouched.
"""

from __future__ import annotations

import dataclasses
import json
import re
import uuid
from typing import Any, Literal

# 16:9 widescreen is the modern PowerPoint default. We carry slide_size
# through the deck so widescreen / 4:3 / custom decks all validate against
# their actual canvas (per Codex P1 advisory: never assume 9144000×6858000).
DEFAULT_SLIDE_SIZE_EMU: tuple[int, int] = (12_192_000, 6_858_000)  # 13.333" × 7.5"

# Title of the divider slide the assembler inserts before archived slides, so
# the never-delete promise materialises in the output deck. Shared by the
# assembler and the validator (which surfaces an info note when it sees it).
ARCHIVE_DIVIDER_TITLE = "// archived"

LayoutName = Literal[
    "title",
    "title_content",
    "two_column",
    "chart",
    "image_text",
    "table",
    "divider",
    "closing",
]
ThemeName = Literal["corporate", "dark-tech", "minimal"]
ChartType = Literal[
    "bar",
    "bar_stacked",
    "line",
    "pie",
    "doughnut",
    "scatter",
    "area",
]


@dataclasses.dataclass
class Run:
    text: str
    bold: bool = False
    italic: bool = False
    size_pt: int | None = None
    color_hex: str | None = None  # "#RRGGBB"


@dataclasses.dataclass
class Paragraph:
    runs: list[Run] = dataclasses.field(default_factory=list)
    bullet: bool = False
    indent: int = 0


@dataclasses.dataclass
class ChartSeries:
    name: str
    values: list[float]


@dataclasses.dataclass
class Chart:
    type: ChartType
    categories: list[str]
    series: list[ChartSeries]
    title: str | None = None


@dataclasses.dataclass
class TableSpec:
    headers: list[str]
    rows: list[list[str]]


@dataclasses.dataclass
class IconGrid:
    items: list[dict[str, str]]  # [{label, icon}]


@dataclasses.dataclass
class Diagram:
    steps: list[str]  # ordered left-to-right process-flow boxes


@dataclasses.dataclass
class Visual:
    kind: Literal["chart", "image", "icon_grid", "table", "diagram"]
    chart: Chart | None = None
    table: TableSpec | None = None
    image_path: str | None = None
    icon_grid: IconGrid | None = None
    diagram: Diagram | None = None


@dataclasses.dataclass
class Slide:
    id: str  # stable across edits - UUID
    layout: LayoutName
    title: str
    body: list[Paragraph] = dataclasses.field(default_factory=list)
    # Explicit two-column body for the `two_column` layout. When present it
    # drives the left/right content placeholders; when absent the renderer
    # splits the flat `body` in half. Keeps `{"columns": ...}` payloads
    # round-tripping through the schema layer.
    body_columns: list[list[Paragraph]] | None = None
    visual: Visual | None = None
    speaker_notes: str | None = None


@dataclasses.dataclass
class Deck:
    id: str
    theme: ThemeName
    title: str
    slides: list[Slide] = dataclasses.field(default_factory=list)
    archived: list[Slide] = dataclasses.field(default_factory=list)
    audience: str | None = None
    locale: str = "en-GB"
    slide_size_emu: tuple[int, int] = DEFAULT_SLIDE_SIZE_EMU


# ── Helpers ────────────────────────────────────────────────────────────


def new_slide_id() -> str:
    return f"slide-{uuid.uuid4().hex[:12]}"


def new_deck_id() -> str:
    return f"deck-{uuid.uuid4().hex[:12]}"


# Deck/slide ids end up as on-disk path segments (slides/<id>.pptx,
# preview/<id>.png, decks/<deck_id>/), so they must never contain path
# separators, "..", or a leading dot. Ids we mint match this; ids supplied
# by the model JSON or a WS client are checked against it before use.
_SAFE_ID_RE = re.compile(r"^[A-Za-z0-9][A-Za-z0-9_-]{0,63}$")


def is_safe_id(value: object) -> bool:
    """True if `value` is a string usable as a single safe path segment."""
    return isinstance(value, str) and bool(_SAFE_ID_RE.match(value))


_HEX_RE = re.compile(r"^#[0-9A-Fa-f]{6}$")


class SchemaError(ValueError):
    """Raised when JSON cannot be coerced into a Deck/Slide."""


def _coerce_run(d: dict) -> Run:
    if "text" not in d or not isinstance(d["text"], str):
        raise SchemaError(f"run missing 'text': {d!r}")
    color = d.get("color_hex")
    if color is not None and not _HEX_RE.match(color):
        raise SchemaError(f"color_hex must be #RRGGBB: {color!r}")
    return Run(
        text=d["text"],
        bold=bool(d.get("bold", False)),
        italic=bool(d.get("italic", False)),
        size_pt=d.get("size_pt"),
        color_hex=color,
    )


def _coerce_paragraph(d: dict) -> Paragraph:
    runs = [_coerce_run(r) for r in d.get("runs", [])]
    return Paragraph(runs=runs, bullet=bool(d.get("bullet", False)), indent=int(d.get("indent", 0)))


def _coerce_chart(d: dict) -> Chart:
    return Chart(
        type=d["type"],
        categories=list(d.get("categories", [])),
        series=[ChartSeries(name=s["name"], values=list(s.get("values", []))) for s in d.get("series", [])],
        title=d.get("title"),
    )


def _coerce_visual(d: dict | None) -> Visual | None:
    if d is None:
        return None
    kind = d["kind"]
    visual = Visual(kind=kind)
    if "chart" in d and d["chart"]:
        visual.chart = _coerce_chart(d["chart"])
    if "table" in d and d["table"]:
        visual.table = TableSpec(headers=list(d["table"]["headers"]), rows=[list(r) for r in d["table"]["rows"]])
    if "image_path" in d:
        visual.image_path = d["image_path"]
    if "icon_grid" in d and d["icon_grid"]:
        visual.icon_grid = IconGrid(items=list(d["icon_grid"]["items"]))
    if "diagram" in d and d["diagram"]:
        visual.diagram = Diagram(steps=[str(s) for s in d["diagram"]["steps"]])
    return visual


def _coerce_body_columns(d: dict) -> list[list[Paragraph]] | None:
    cols = d.get("body_columns")
    if not cols:
        return None
    return [[_coerce_paragraph(p) for p in col] for col in cols]


def _coerce_slide(d: dict) -> Slide:
    if "layout" not in d:
        raise SchemaError(f"slide missing 'layout': {d!r}")
    raw_id = d.get("id")
    return Slide(
        # The model controls this id and it becomes a filename, so a value
        # with "/" or ".." would escape the deck dir. Drop anything unsafe
        # and mint a fresh id rather than fail the whole build.
        id=raw_id if is_safe_id(raw_id) else new_slide_id(),
        layout=d["layout"],
        title=d.get("title", ""),
        body=[_coerce_paragraph(p) for p in d.get("body", [])],
        body_columns=_coerce_body_columns(d),
        visual=_coerce_visual(d.get("visual")),
        speaker_notes=d.get("speaker_notes"),
    )


def deck_from_dict(d: dict[str, Any]) -> Deck:
    if "theme" not in d:
        raise SchemaError("deck missing 'theme'")
    sz = d.get("slide_size_emu") or DEFAULT_SLIDE_SIZE_EMU
    if not (isinstance(sz, (list, tuple)) and len(sz) == 2):
        raise SchemaError(f"slide_size_emu must be [w, h]: {sz!r}")
    raw_deck_id = d.get("id")
    return Deck(
        id=raw_deck_id if is_safe_id(raw_deck_id) else new_deck_id(),
        theme=d["theme"],
        title=d.get("title", "Untitled"),
        slides=[_coerce_slide(s) for s in d.get("slides", [])],
        archived=[_coerce_slide(s) for s in d.get("archived", [])],
        audience=d.get("audience"),
        locale=d.get("locale", "en-GB"),
        slide_size_emu=(int(sz[0]), int(sz[1])),
    )


def deck_from_json(text: str) -> Deck:
    return deck_from_dict(json.loads(text))


def deck_to_dict(deck: Deck) -> dict:
    return dataclasses.asdict(deck)


def deck_to_json(deck: Deck, *, indent: int | None = 2) -> str:
    return json.dumps(deck_to_dict(deck), indent=indent, ensure_ascii=False)
