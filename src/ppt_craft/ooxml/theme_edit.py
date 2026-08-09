"""Theme palette + font rewrites - applied to EVERY ppt/theme/*.xml part.

Multi-master decks have multiple theme parts (theme1.xml, theme2.xml, …).
The previous "edit theme1.xml" shortcut from Codex iter-2 P1 silently
missed the other masters; we now walk the part index from
[Content_Types].xml and rewrite every one.
"""

from __future__ import annotations

from collections.abc import Mapping

from lxml import etree

from ppt_craft.ooxml.unpack import PptxPackage, enumerate_parts, iter_xml, write_xml

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"


def _A(tag: str) -> str:
    return f"{{{A_NS}}}{tag}"


def set_palette(pkg: PptxPackage, palette: Mapping[str, str]) -> int:
    """Rewrite `<a:clrScheme>` slots across every theme part.

    `palette` keys are slot names ("dk1", "lt1", "accent1"…), values are
    "RRGGBB" hex (no #). Returns count of theme parts updated.
    """
    idx = enumerate_parts(pkg)
    touched = 0
    for path, root in iter_xml(pkg, idx.themes):
        clr_scheme = root.find(f".//{_A('themeElements')}/{_A('clrScheme')}")
        if clr_scheme is None:
            continue
        for slot, hex_rgb in palette.items():
            slot_elem = clr_scheme.find(_A(slot))
            if slot_elem is None:
                continue
            # Slots may carry <a:srgbClr> OR <a:sysClr>; normalise to srgbClr.
            for child in list(slot_elem):
                slot_elem.remove(child)
            srgb = etree.SubElement(slot_elem, _A("srgbClr"))
            srgb.set("val", hex_rgb.upper())
        write_xml(pkg, path, root)
        touched += 1
    return touched


def set_fonts(pkg: PptxPackage, *, heading: str | None = None, body: str | None = None) -> int:
    """Rewrite `<a:fontScheme>` heading + body fonts across every theme part."""
    if heading is None and body is None:
        return 0
    idx = enumerate_parts(pkg)
    touched = 0
    for path, root in iter_xml(pkg, idx.themes):
        font_scheme = root.find(f".//{_A('themeElements')}/{_A('fontScheme')}")
        if font_scheme is None:
            continue
        if heading is not None:
            for major in font_scheme.findall(f"{_A('majorFont')}/{_A('latin')}"):
                major.set("typeface", heading)
        if body is not None:
            for minor in font_scheme.findall(f"{_A('minorFont')}/{_A('latin')}"):
                minor.set("typeface", body)
        write_xml(pkg, path, root)
        touched += 1
    return touched
