"""Build the three baked theme `.pptx` templates.

Strategy: start from python-pptx's default `Presentation()` (gives the
standard built-in layouts), then rewrite `ppt/theme/theme1.xml`'s
`<a:clrScheme>` and `<a:fontScheme>` to swap palette + fonts. This is
the simplest path to "branded base templates" without implementing a
full slide-master authoring stack.

Per-theme metadata lands in `<name>.theme.json` so the engine knows the
palette + font names without re-parsing the .pptx.

Theme builder also writes the taskpane icons (one accent per theme is
overkill for the icon - ship one shared icon). 16:9 widescreen is the
default per Codex iteration 3 advisory (never assume 4:3).

LayoutName → built-in layout index mapping (default Office layouts):
   title          0   Title Slide
   title_content  1   Title and Content
   divider        2   Section Header
   two_column     3   Two Content
   chart          5   Title Only      (chart drawn programmatically below)
   table          5   Title Only      (table drawn programmatically below)
   image_text     8   Picture with Caption
   closing        5   Title Only
"""

from __future__ import annotations

import io
import json
import zipfile
from dataclasses import dataclass
from pathlib import Path

from lxml import etree
from pptx import Presentation
from pptx.util import Emu

from ppt_craft.themes import KNOWN_THEMES, theme_meta_path, theme_path
from ppt_craft.themes.icons import build_icons

# ── Theme palettes ──────────────────────────────────────────────────


@dataclass
class ThemeSpec:
    name: str
    palette: dict[str, str]  # OOXML clrScheme slot → "RRGGBB" (no #)
    title_font: str  # major (heading) font face
    body_font: str  # minor (body) font face
    background: str  # slide background hex (display only; not applied to master)


THEMES: dict[str, ThemeSpec] = {
    "corporate": ThemeSpec(
        name="corporate",
        palette={
            "lt1": "FFFFFF",
            "dk1": "0A2540",  # bg / text
            "lt2": "F4F1E6",
            "dk2": "1E3A5F",
            "accent1": "0A2540",
            "accent2": "C9A227",  # navy + gold
            "accent3": "5C7A99",
            "accent4": "8C9DA8",
            "accent5": "B6845A",
            "accent6": "D4D2C7",
            "hlink": "0066CC",
            "folHlink": "954F72",
        },
        title_font="Georgia",
        body_font="Inter",
        background="FFFFFF",
    ),
    "dark-tech": ThemeSpec(
        name="dark-tech",
        palette={
            "lt1": "F3EFE5",
            "dk1": "13151A",
            "lt2": "2A2A26",
            "dk2": "0A0B0E",
            "accent1": "22D3EE",
            "accent2": "A78BFA",  # cyan + violet
            "accent3": "F472B6",
            "accent4": "FBBF24",
            "accent5": "34D399",
            "accent6": "F87171",
            "hlink": "22D3EE",
            "folHlink": "A78BFA",
        },
        title_font="JetBrains Mono",
        body_font="Inter",
        background="13151A",
    ),
    "minimal": ThemeSpec(
        name="minimal",
        palette={
            "lt1": "FFFFFF",
            "dk1": "111111",
            "lt2": "F5F5F5",
            "dk2": "262626",
            "accent1": "111111",
            "accent2": "E11D48",  # black + crimson
            "accent3": "525252",
            "accent4": "A3A3A3",
            "accent5": "737373",
            "accent6": "D4D4D4",
            "hlink": "E11D48",
            "folHlink": "525252",
        },
        title_font="Inter",
        body_font="Inter",
        background="FFFFFF",
    ),
}

# 16:9 widescreen (default modern PowerPoint geometry - NOT the 4:3 default)
SLIDE_W_EMU = 12_192_000  # 13.333"
SLIDE_H_EMU = 6_858_000  # 7.5"

# Layout name → built-in layout index in the default Office master.
LAYOUT_INDEX: dict[str, int] = {
    "title": 0,
    "title_content": 1,
    "divider": 2,
    "two_column": 3,
    "chart": 5,
    "table": 5,
    "image_text": 8,
    "closing": 5,
}

# OOXML namespaces (see ECMA-376 §11)
NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
}
A = lambda tag: f"{{{NS['a']}}}{tag}"  # noqa: E731
P = lambda tag: f"{{{NS['p']}}}{tag}"  # noqa: E731


def _rewrite_theme_palette(theme_xml_bytes: bytes, palette: dict[str, str], title_font: str, body_font: str) -> bytes:
    """Rewrite <a:clrScheme> + <a:fontScheme> in a theme part."""
    root = etree.fromstring(theme_xml_bytes)
    elems = root.find(f".//{A('themeElements')}")
    if elems is None:
        raise RuntimeError("themeElements missing - not a valid theme1.xml")

    clr_scheme = elems.find(A("clrScheme"))
    if clr_scheme is None:
        raise RuntimeError("clrScheme missing")
    for slot, hex_rgb in palette.items():
        slot_elem = clr_scheme.find(A(slot))
        if slot_elem is None:
            continue
        # Slot may hold <a:srgbClr> or <a:sysClr>; normalise to srgbClr.
        for child in list(slot_elem):
            slot_elem.remove(child)
        srgb = etree.SubElement(slot_elem, A("srgbClr"))
        srgb.set("val", hex_rgb.upper())

    font_scheme = elems.find(A("fontScheme"))
    if font_scheme is not None:
        for major in font_scheme.findall(f"{A('majorFont')}/{A('latin')}"):
            major.set("typeface", title_font)
        for minor in font_scheme.findall(f"{A('minorFont')}/{A('latin')}"):
            minor.set("typeface", body_font)

    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _apply_theme_to_pptx(pptx_bytes: bytes, spec: ThemeSpec) -> bytes:
    """Open pptx_bytes, rewrite EVERY ppt/theme/*.xml, return new bytes.

    Iterating every theme part (not just theme1.xml) handles multi-master
    decks correctly per Codex iteration 2 P1 finding.
    """
    src = io.BytesIO(pptx_bytes)
    dst = io.BytesIO()
    with zipfile.ZipFile(src, "r") as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename.startswith("ppt/theme/") and item.filename.endswith(".xml"):
                data = _rewrite_theme_palette(data, spec.palette, spec.title_font, spec.body_font)
            zout.writestr(item, data)
    return dst.getvalue()


def build_one(name: str, *, out_dir: Path | None = None) -> tuple[Path, str]:
    """Build a single theme. Returns (pptx_path, info)."""
    if name not in THEMES:
        raise ValueError(f"unknown theme: {name!r}; pick from {sorted(THEMES)}")
    spec = THEMES[name]
    out_dir = out_dir or theme_path(name).parent

    # 1. Render a baseline deck with python-pptx so we get valid masters.
    prs = Presentation()
    prs.slide_width = Emu(SLIDE_W_EMU)
    prs.slide_height = Emu(SLIDE_H_EMU)
    buf = io.BytesIO()
    prs.save(buf)
    base_bytes = buf.getvalue()

    # 2. Rewrite the theme palette + fonts.
    branded_bytes = _apply_theme_to_pptx(base_bytes, spec)

    # 3. Persist the .pptx + sidecar metadata.
    pptx_target = out_dir / f"{name}.pptx"
    pptx_target.write_bytes(branded_bytes)
    meta = {
        "name": name,
        "palette": spec.palette,
        "title_font": spec.title_font,
        "body_font": spec.body_font,
        "background": spec.background,
        "slide_size_emu": [SLIDE_W_EMU, SLIDE_H_EMU],
        "layout_index": LAYOUT_INDEX,
    }
    theme_meta_path(name).write_text(json.dumps(meta, indent=2))

    return pptx_target, f"{pptx_target.stat().st_size // 1024}KB · 16:9 widescreen"


def build_all(*, out_dir: Path | None = None) -> list[tuple[str, Path, str]]:
    """Build every known theme + the manifest icons."""
    out: list[tuple[str, Path, str]] = []
    for name in KNOWN_THEMES:
        path, info = build_one(name, out_dir=out_dir)
        out.append((name, path, info))
    # Icons live next to the taskpane SPA assets; build them here too.
    for icon in build_icons(force=True):
        out.append((icon.name, icon, f"{icon.stat().st_size}B"))
    return out
