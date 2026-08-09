"""Deck registry - what the standalone UI talks to.

Each WS draft session creates a Deck row and appends Slide rows as
build_one_slide() returns. Routes for `/preview/{slide_id}.png` and
`/download.pptx` read from this registry.

Durable: every mutation rewrites a `registry.json` manifest under
~/.local/share/ppt-craft/decks/<deck_id>/, the single source of truth for
server state (metadata, storyline, live + archived slide order, artefact
names keyed by slide_id, slide schema). `rehydrate()` rebuilds the in-memory
store from those manifests on boot, so decks survive a restart. Artefacts are
slide_id-keyed (slides/<slide_id>.pptx) so reorder needs no file moves and
replace overwrites in place.
"""

from __future__ import annotations

import dataclasses
import json
import os
import threading
import time
from collections.abc import Iterable
from pathlib import Path

from ppt_craft.schema import Slide, is_safe_id

DECKS_ROOT = Path.home() / ".local" / "share" / "ppt-craft" / "decks"


@dataclasses.dataclass
class SlideRow:
    slide_id: str  # opaque schema id
    index: int  # position in deck
    title: str
    layout: str
    one_slide_pptx: Path  # on-disk one-slide .pptx
    preview_png: Path | None  # on-disk PNG (None until rendered)
    schema: Slide


@dataclasses.dataclass
class DeckRow:
    deck_id: str
    theme: str
    intent: str
    audience: str | None
    created_ts: float
    slides: list[SlideRow] = dataclasses.field(default_factory=list)
    archived: list[SlideRow] = dataclasses.field(default_factory=list)
    storyline: list[dict] = dataclasses.field(default_factory=list)
    out_dir: Path = dataclasses.field(default_factory=lambda: Path("/tmp"))
    # Cooperative cancel - engine checks between slides + iterations.
    cancel_requested: bool = False
    # True while a build/edit runner is appending slides; reorder/delete are
    # rejected while set so partial decks can't be reshuffled mid-build.
    build_active: bool = False

    def by_id(self, slide_id: str) -> SlideRow | None:
        for s in self.slides:
            if s.slide_id == slide_id:
                return s
        return None


class DeckRegistry:
    """Process-local deck store. Thread-safe (engine writes from a worker thread)."""

    def __init__(self) -> None:
        self._lock = threading.Lock()
        self._decks: dict[str, DeckRow] = {}

    def create(self, *, deck_id: str, theme: str, intent: str, audience: str | None) -> DeckRow:
        # deck_id can come straight from a WS client message and becomes a
        # path segment under DECKS_ROOT, so reject traversal before touching
        # the filesystem.
        if not is_safe_id(deck_id):
            raise ValueError(f"invalid deck_id: {deck_id!r}")
        out_dir = DECKS_ROOT / deck_id
        out_dir.mkdir(parents=True, exist_ok=True)
        out_dir.chmod(0o700)
        (out_dir / "preview").mkdir(exist_ok=True)
        (out_dir / "slides").mkdir(exist_ok=True)
        row = DeckRow(
            deck_id=deck_id, theme=theme, intent=intent, audience=audience, created_ts=time.time(), out_dir=out_dir
        )
        with self._lock:
            self._decks[deck_id] = row
            _persist(row)
        return row

    def get(self, deck_id: str) -> DeckRow | None:
        with self._lock:
            return self._decks.get(deck_id)

    def list(self) -> Iterable[DeckRow]:
        with self._lock:
            return list(self._decks.values())

    def add_slide(self, deck_id: str, *, schema: Slide, one_slide_pptx_bytes: bytes) -> SlideRow:
        deck = self.get(deck_id)
        if deck is None:
            raise KeyError(f"unknown deck_id: {deck_id}")
        with self._lock:
            idx = len(deck.slides)
            pptx_path = deck.out_dir / "slides" / f"{schema.id}.pptx"
            pptx_path.write_bytes(one_slide_pptx_bytes)
            row = SlideRow(
                slide_id=schema.id,
                index=idx,
                title=schema.title,
                layout=schema.layout,
                one_slide_pptx=pptx_path,
                preview_png=None,
                schema=schema,
            )
            deck.slides.append(row)
            _persist(deck)
        return row

    def replace_slide(
        self, deck_id: str, *, target_slide_id: str, schema: Slide, one_slide_pptx_bytes: bytes
    ) -> SlideRow:
        deck = self.get(deck_id)
        if deck is None:
            raise KeyError(f"unknown deck_id: {deck_id}")
        with self._lock:
            for i, row in enumerate(deck.slides):
                if row.slide_id == target_slide_id:
                    # Drop the old artefact if the id changed (keep disk canonical).
                    if schema.id != target_slide_id:
                        row.one_slide_pptx.unlink(missing_ok=True)
                        if row.preview_png is not None:
                            row.preview_png.unlink(missing_ok=True)
                    pptx_path = deck.out_dir / "slides" / f"{schema.id}.pptx"
                    pptx_path.write_bytes(one_slide_pptx_bytes)
                    new_row = SlideRow(
                        slide_id=schema.id,
                        index=i,
                        title=schema.title,
                        layout=schema.layout,
                        one_slide_pptx=pptx_path,
                        preview_png=None,
                        schema=schema,
                    )
                    deck.slides[i] = new_row
                    _persist(deck)
                    return new_row
        raise KeyError(f"target_slide_id not found: {target_slide_id}")

    def reorder_slides(self, deck_id: str, slide_ids: list[str]) -> bool:
        """Reorder live slides to match `slide_ids`; re-index in place.

        Unlisted slides keep their relative order after the listed ones.
        Returns False if the deck is unknown.
        """
        deck = self.get(deck_id)
        if deck is None:
            return False
        with self._lock:
            order = {sid: i for i, sid in enumerate(slide_ids)}
            deck.slides.sort(key=lambda r: order.get(r.slide_id, len(order)))
            for i, row in enumerate(deck.slides):
                row.index = i
            _persist(deck)
        return True

    def archive_slide(self, deck_id: str, slide_id: str) -> bool:
        """Move a slide to the archived list (never delete); re-index the rest.

        Returns False if the deck or slide is unknown.
        """
        deck = self.get(deck_id)
        if deck is None:
            return False
        with self._lock:
            for i, row in enumerate(deck.slides):
                if row.slide_id == slide_id:
                    deck.slides.pop(i)
                    deck.archived.append(row)
                    for j, r in enumerate(deck.slides):
                        r.index = j
                    _persist(deck)
                    return True
        return False

    def set_preview(self, deck_id: str, slide_id: str, png_path: Path) -> None:
        deck = self.get(deck_id)
        if deck is None:
            return
        with self._lock:
            for row in deck.slides:
                if row.slide_id == slide_id:
                    row.preview_png = png_path
                    _persist(deck)
                    return

    def set_storyline(self, deck_id: str, storyline: list[dict]) -> None:
        deck = self.get(deck_id)
        if deck is None:
            return
        with self._lock:
            deck.storyline = storyline
            _persist(deck)

    def request_cancel(self, deck_id: str) -> bool:
        """Flag the deck for cancellation. Returns True if it existed."""
        deck = self.get(deck_id)
        if deck is None:
            return False
        with self._lock:
            deck.cancel_requested = True
        return True

    def is_cancelled(self, deck_id: str) -> bool:
        deck = self.get(deck_id)
        return deck is not None and deck.cancel_requested

    def clear_cancel(self, deck_id: str) -> None:
        deck = self.get(deck_id)
        if deck is None:
            return
        with self._lock:
            deck.cancel_requested = False

    def set_build_active(self, deck_id: str, active: bool) -> None:
        deck = self.get(deck_id)
        if deck is None:
            return
        with self._lock:
            deck.build_active = active

    def is_build_active(self, deck_id: str) -> bool:
        deck = self.get(deck_id)
        return deck is not None and deck.build_active

    def rehydrate(self) -> int:
        """Rebuild the in-memory store from on-disk manifests. Returns deck count.

        Reads only `registry.json` per deck dir (loose artefacts are ignored),
        so reorder/replace/archive leave no stale state to resurrect.
        """
        if not DECKS_ROOT.exists():
            return 0
        loaded = 0
        for deck_dir in sorted(DECKS_ROOT.iterdir()):
            manifest = deck_dir / "registry.json"
            if not manifest.is_file():
                continue
            try:
                data = json.loads(manifest.read_text())
                deck = _deck_from_manifest(data, deck_dir)
            except OSError, ValueError, KeyError:
                continue
            with self._lock:
                self._decks[deck.deck_id] = deck
            loaded += 1
        return loaded


# ── Manifest persistence (single source of truth for server state) ──


def _slide_row_to_dict(row: SlideRow) -> dict:
    return {
        "slide_id": row.slide_id,
        "index": row.index,
        "title": row.title,
        "layout": row.layout,
        "pptx": row.one_slide_pptx.name,
        "preview": row.preview_png.name if row.preview_png is not None else None,
        "schema": dataclasses.asdict(row.schema),
    }


def _manifest_dict(deck: DeckRow) -> dict:
    return {
        "deck_id": deck.deck_id,
        "theme": deck.theme,
        "intent": deck.intent,
        "audience": deck.audience,
        "created_ts": deck.created_ts,
        "storyline": deck.storyline,
        "slides": [_slide_row_to_dict(r) for r in deck.slides],
        "archived": [_slide_row_to_dict(r) for r in deck.archived],
    }


def _persist(deck: DeckRow) -> None:
    """Atomically write the deck manifest (temp + replace, 0600)."""
    path = deck.out_dir / "registry.json"
    tmp = deck.out_dir / "registry.json.tmp"
    tmp.write_text(json.dumps(_manifest_dict(deck), ensure_ascii=False, indent=2))
    os.replace(tmp, path)
    path.chmod(0o600)


def _deck_from_manifest(data: dict, deck_dir: Path) -> DeckRow:
    from ppt_craft.schema import _coerce_slide

    def _row(d: dict) -> SlideRow:
        return SlideRow(
            slide_id=d["slide_id"],
            index=d["index"],
            title=d.get("title", ""),
            layout=d.get("layout", "title_content"),
            one_slide_pptx=deck_dir / "slides" / d["pptx"],
            preview_png=(deck_dir / "preview" / d["preview"]) if d.get("preview") else None,
            schema=_coerce_slide(d["schema"]),
        )

    return DeckRow(
        deck_id=data["deck_id"],
        theme=data.get("theme", "corporate"),
        intent=data.get("intent", ""),
        audience=data.get("audience"),
        created_ts=data.get("created_ts", 0.0),
        slides=[_row(s) for s in data.get("slides", [])],
        archived=[_row(s) for s in data.get("archived", [])],
        storyline=data.get("storyline", []),
        out_dir=deck_dir,
    )


# Process-singleton. Server consumes via state.registry.
REGISTRY = DeckRegistry()
