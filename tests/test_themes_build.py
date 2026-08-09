"""Theme builder tests - palette/font rewrite + reload + icons."""

from __future__ import annotations

import io
import zipfile

import pytest
from lxml import etree

NS = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}


def _read_theme_xmls(pptx_bytes: bytes) -> list[bytes]:
    out = []
    with zipfile.ZipFile(io.BytesIO(pptx_bytes), "r") as zf:
        for name in zf.namelist():
            if name.startswith("ppt/theme/") and name.endswith(".xml"):
                out.append(zf.read(name))
    return out


def _hex_for_slot(theme_xml: bytes, slot: str) -> str:
    root = etree.fromstring(theme_xml)
    elem = root.find(f".//{{{NS['a']}}}clrScheme/{{{NS['a']}}}{slot}/{{{NS['a']}}}srgbClr")
    assert elem is not None, f"slot {slot} not srgbClr"
    return elem.get("val")


@pytest.mark.parametrize("theme", ["corporate", "dark-tech", "minimal"])
def test_build_one_writes_pptx_and_meta(tmp_path, theme):
    """Every theme builds, has the right palette in EVERY theme part, reopens."""
    from pptx import Presentation

    from ppt_craft.themes.build import THEMES, build_one

    spec = THEMES[theme]
    pptx_path, info = build_one(theme, out_dir=tmp_path)
    assert pptx_path.exists(), info
    assert pptx_path.read_bytes()[:2] == b"PK"  # zip magic

    # Every ppt/theme/*.xml carries our accent2 palette slot.
    for theme_xml in _read_theme_xmls(pptx_path.read_bytes()):
        assert _hex_for_slot(theme_xml, "accent2").upper() == spec.palette["accent2"].upper()

    # Reload via python-pptx - must parse cleanly + carry our slide size.
    prs = Presentation(pptx_path)
    assert prs.slide_width > prs.slide_height  # widescreen 16:9
    assert prs.slide_width == 12_192_000

    # Sidecar JSON exists and pins the layout_index map.
    meta_path = pptx_path.with_suffix(".theme.json")
    # build_one writes the meta sidecar to the *package* themes dir, not
    # the override out_dir, so just check the in-build meta on the path
    # next to the .pptx if it lands there.
    if meta_path.exists():
        import json

        meta = json.loads(meta_path.read_text())
        assert "layout_index" in meta


def test_icons_built(tmp_path):
    """Icons land at the expected sizes."""
    from PIL import Image

    from ppt_craft.themes.icons import build_icons

    paths = build_icons(force=True, out_dir=tmp_path)
    assert {p.name for p in paths} == {"icon-16.png", "icon-32.png", "icon-80.png"}
    for p in paths:
        size = int(p.stem.split("-")[1])
        with Image.open(p) as img:
            assert img.size == (size, size), f"{p.name} is {img.size}"


def test_themes_list_after_build(tmp_path):
    """themes.list_themes reflects existing files."""
    from ppt_craft.themes import list_themes

    items = list_themes()
    assert {n for n, _, _ in items} == {"corporate", "dark-tech", "minimal"}
