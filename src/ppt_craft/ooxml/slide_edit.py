"""Surgical mutators on `ppt/slides/slideN.xml`.

Operates on lxml roots in-place; callers wrap with `unpack.write_xml(pkg, path, root)`.
"""

from __future__ import annotations

from collections.abc import Iterable

from lxml import etree

from ppt_craft.schema import Paragraph, Run

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"


def _A(tag: str) -> str:
    return f"{{{A_NS}}}{tag}"


def _P(tag: str) -> str:
    return f"{{{P_NS}}}{tag}"


def find_shape_by_id(slide_root, shape_id: str):
    """Locate a `<p:sp>` (or `<p:graphicFrame>`/`<p:pic>`) by `id` attr."""
    for sp in slide_root.iter(_P("sp"), _P("graphicFrame"), _P("pic")):
        nv = sp.find(f".//{_P('cNvPr')}")
        if nv is not None and nv.get("id") == shape_id:
            return sp
    return None


def get_shape_text(shape) -> str:
    """Concatenate every `<a:t>` text inside the shape's text body."""
    if shape is None:
        return ""
    parts: list[str] = []
    for t in shape.iter(_A("t")):
        parts.append(t.text or "")
    return "".join(parts)


def _build_run_xml(run: Run) -> etree._Element:
    """Build `<a:r><a:rPr/><a:t>…</a:t></a:r>` for one Run."""
    r = etree.Element(_A("r"))
    rpr = etree.SubElement(r, _A("rPr"))
    rpr.set("lang", "en-GB")
    if run.bold:
        rpr.set("b", "1")
    if run.italic:
        rpr.set("i", "1")
    if run.size_pt is not None:
        # OOXML uses hundredths of a point.
        rpr.set("sz", str(run.size_pt * 100))
    if run.color_hex:
        fill = etree.SubElement(rpr, _A("solidFill"))
        srgb = etree.SubElement(fill, _A("srgbClr"))
        srgb.set("val", run.color_hex.lstrip("#").upper())
    t = etree.SubElement(r, _A("t"))
    t.text = run.text
    return r


def _build_paragraph_xml(p: Paragraph) -> etree._Element:
    """Build `<a:p>` from a Paragraph (bullets via `<a:buChar>` if requested)."""
    para = etree.Element(_A("p"))
    ppr = etree.SubElement(para, _A("pPr"))
    if p.indent:
        ppr.set("lvl", str(p.indent))
    if p.bullet:
        bu = etree.SubElement(ppr, _A("buChar"))
        bu.set("char", "•")
    else:
        # Explicit no-bullet keeps PowerPoint from inheriting the layout's bullet.
        etree.SubElement(ppr, _A("buNone"))
    for run in p.runs:
        para.append(_build_run_xml(run))
    return para


def apply_paragraphs(shape, paragraphs: Iterable[Paragraph]) -> int:
    """Replace the shape's text body with `paragraphs`.

    Returns the number of paragraphs written. Raises ValueError if the shape
    has no `<p:txBody>` (e.g. it's an image, group, or chart frame).
    """
    if shape is None:
        raise ValueError("shape is None")
    txbody = shape.find(_P("txBody"))
    if txbody is None:
        raise ValueError("shape has no <p:txBody> - not editable as text")

    # Preserve `<a:bodyPr>` + `<a:lstStyle>`; nuke the existing `<a:p>` set.
    keep = []
    for child in list(txbody):
        if child.tag == _A("p"):
            txbody.remove(child)
        else:
            keep.append(child)

    count = 0
    for p in paragraphs:
        txbody.append(_build_paragraph_xml(p))
        count += 1
    if count == 0:
        # PowerPoint requires at least one `<a:p>` even if empty.
        empty = etree.SubElement(txbody, _A("p"))
        etree.SubElement(empty, _A("endParaRPr")).set("lang", "en-GB")
    return count


def set_run_text(shape, *, paragraph_idx: int, run_idx: int, text: str) -> bool:
    """Update a specific `<a:r>/<a:t>` in-place. Returns True on success."""
    if shape is None:
        return False
    txbody = shape.find(_P("txBody"))
    if txbody is None:
        return False
    paragraphs = txbody.findall(_A("p"))
    if not (0 <= paragraph_idx < len(paragraphs)):
        return False
    runs = paragraphs[paragraph_idx].findall(_A("r"))
    if not (0 <= run_idx < len(runs)):
        return False
    t = runs[run_idx].find(_A("t"))
    if t is None:
        return False
    t.text = text
    return True


def move_shape(shape, *, off_emu: tuple[int, int] | None = None, ext_emu: tuple[int, int] | None = None) -> bool:
    """Set `<a:off x y/>` and/or `<a:ext cx cy/>` on the shape's xfrm."""
    if shape is None:
        return False
    sp_pr = shape.find(f"{_P('spPr')}")
    if sp_pr is None:
        return False
    xfrm = sp_pr.find(_A("xfrm"))
    if xfrm is None:
        xfrm = etree.SubElement(sp_pr, _A("xfrm"))
    if off_emu is not None:
        off = xfrm.find(_A("off"))
        if off is None:
            off = etree.SubElement(xfrm, _A("off"))
        off.set("x", str(off_emu[0]))
        off.set("y", str(off_emu[1]))
    if ext_emu is not None:
        ext = xfrm.find(_A("ext"))
        if ext is None:
            ext = etree.SubElement(xfrm, _A("ext"))
        ext.set("cx", str(ext_emu[0]))
        ext.set("cy", str(ext_emu[1]))
    return True


def shape_bbox_emu(shape) -> tuple[int, int, int, int] | None:
    """Return `(x, y, cx, cy)` from the shape's `<a:xfrm>`, or None."""
    if shape is None:
        return None
    sp_pr = shape.find(f"{_P('spPr')}")
    if sp_pr is None:
        return None
    xfrm = sp_pr.find(_A("xfrm"))
    if xfrm is None:
        return None
    off = xfrm.find(_A("off"))
    ext = xfrm.find(_A("ext"))
    if off is None or ext is None:
        return None
    return (int(off.get("x", 0)), int(off.get("y", 0)), int(ext.get("cx", 0)), int(ext.get("cy", 0)))
