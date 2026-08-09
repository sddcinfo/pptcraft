"""Baked .pptx theme templates (corporate / dark-tech / minimal).

Real builder lives in `themes/build.py` and lands in P2. For now this
sub-package exposes a discovery helper so the CLI can list what's there.
"""

from __future__ import annotations

from pathlib import Path

THEMES_DIR = Path(__file__).parent
KNOWN_THEMES = ("corporate", "dark-tech", "minimal")


def theme_path(name: str) -> Path:
    return THEMES_DIR / f"{name}.pptx"


def theme_meta_path(name: str) -> Path:
    return THEMES_DIR / f"{name}.theme.json"


def list_themes() -> list[tuple[str, bool, str]]:
    """Return [(name, exists, info)]."""
    out: list[tuple[str, bool, str]] = []
    for name in KNOWN_THEMES:
        p = theme_path(name)
        if p.exists():
            out.append((name, True, f"{p.stat().st_size // 1024}KB"))
        else:
            out.append((name, False, "(not built - run `sddc ppt themes build`)"))
    return out


def build_one(name: str) -> tuple[Path, str]:
    """Build a single theme. Wraps `build.py` so the CLI can stay lazy."""
    from ppt_craft.themes.build import build_one as _build_one

    return _build_one(name)


def build_all() -> list[tuple[str, Path, str]]:
    """Build every known theme + the manifest icons."""
    from ppt_craft.themes.build import build_all as _build_all

    return _build_all()
