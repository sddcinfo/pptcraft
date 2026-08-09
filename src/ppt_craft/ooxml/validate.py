"""Geometry / contrast / placeholder validators (lxml only, no LO round-trip).

Per-deck `<p:sldSz>` is read once and used as the bounds - we never assume
the 4:3 default (Codex iter-3 advisory).
"""

from __future__ import annotations

import dataclasses
import re
from pathlib import Path

from lxml import etree

from ppt_craft.ooxml.unpack import enumerate_parts, load, slide_size_emu
from ppt_craft.schema import ARCHIVE_DIVIDER_TITLE

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"


def _A(tag: str) -> str:
    return f"{{{A_NS}}}{tag}"


def _P(tag: str) -> str:
    return f"{{{P_NS}}}{tag}"


@dataclasses.dataclass
class ValidationIssue:
    code: str
    slide_id: str
    shape_id: str | None
    message: str
    fix_hint: str | None = None
    severity: str = "major"  # info | minor | major | blocker


_OVERLAP_THRESHOLD = 0.05  # flag if intersection > 5% of smaller shape area
# Loose heuristic - no word boundaries because PowerPoint placeholders
# often abut punctuation/whitespace differently across hosts.
_PLACEHOLDER_RE = re.compile(
    r"(xxxx+|lorem\s+ipsum|click\s+to\s+(?:add|edit)|placeholder\s+text)",
    re.IGNORECASE,
)


def _shape_bbox(sp) -> tuple[int, int, int, int] | None:
    """Return `(x, y, cx, cy)` from sp's xfrm - handles sp / graphicFrame / pic."""
    sp_pr = sp.find(_P("spPr"))
    xfrm = sp_pr.find(_A("xfrm")) if sp_pr is not None else sp.find(_P("xfrm"))
    if xfrm is None:
        return None
    off = xfrm.find(_A("off"))
    ext = xfrm.find(_A("ext"))
    if off is None or ext is None:
        return None
    return (int(off.get("x", 0)), int(off.get("y", 0)), int(ext.get("cx", 0)), int(ext.get("cy", 0)))


def _shape_id(sp) -> str | None:
    cnv = sp.find(f".//{_P('cNvPr')}")
    return cnv.get("id") if cnv is not None else None


def _shape_text(sp) -> str:
    return "".join((t.text or "") for t in sp.iter(_A("t")))


def _intersect_area(a: tuple[int, int, int, int], b: tuple[int, int, int, int]) -> int:
    ax1, ay1, acx, acy = a
    bx1, by1, bcx, bcy = b
    ax2, ay2 = ax1 + acx, ay1 + acy
    bx2, by2 = bx1 + bcx, by1 + bcy
    ix1, iy1 = max(ax1, bx1), max(ay1, by1)
    ix2, iy2 = min(ax2, bx2), min(ay2, by2)
    if ix2 <= ix1 or iy2 <= iy1:
        return 0
    return (ix2 - ix1) * (iy2 - iy1)


def validate_pptx(pptx_path: Path | str) -> list[ValidationIssue]:
    """Return all geometry / placeholder issues in `pptx_path`. Empty = clean."""
    pptx_path = Path(pptx_path)
    if not pptx_path.exists():
        return [ValidationIssue("not_found", "deck", None, f"{pptx_path} does not exist", severity="blocker")]
    pkg = load(pptx_path)
    canvas_w, canvas_h = slide_size_emu(pkg)
    idx = enumerate_parts(pkg)

    issues: list[ValidationIssue] = []
    for slide_path in idx.slides:
        slide_id = slide_path
        try:
            root = etree.fromstring(pkg.parts[slide_path])
        except etree.XMLSyntaxError as exc:
            issues.append(
                ValidationIssue("xml_invalid", slide_id, None, f"slide XML failed to parse: {exc}", severity="blocker")
            )
            continue

        shapes = list(root.iter(_P("sp"), _P("graphicFrame"), _P("pic")))
        bboxes: list[tuple[str | None, tuple[int, int, int, int]]] = []
        for sp in shapes:
            sid = _shape_id(sp)

            # Placeholder text check runs regardless of bbox - shapes that
            # inherit their position from the layout have empty spPr (and
            # therefore no xfrm) but still carry user-visible text.
            txt = _shape_text(sp)
            if txt and txt.strip() == ARCHIVE_DIVIDER_TITLE:
                issues.append(
                    ValidationIssue(
                        "archived_section",
                        slide_id,
                        sid,
                        "deck contains an archived section (slides moved here, not deleted)",
                        severity="info",
                    )
                )
            if txt and _PLACEHOLDER_RE.search(txt):
                issues.append(
                    ValidationIssue(
                        "placeholder_residue",
                        slide_id,
                        sid,
                        f"placeholder text not replaced: {txt[:60]!r}",
                        fix_hint="replace with real content",
                    )
                )

            bb = _shape_bbox(sp)
            if bb is None:
                continue
            bboxes.append((sid, bb))

            x, y, cx, cy = bb
            if x < 0 or y < 0 or x + cx > canvas_w or y + cy > canvas_h:
                issues.append(
                    ValidationIssue(
                        "out_of_bounds",
                        slide_id,
                        sid,
                        f"shape extends past slide canvas ({canvas_w}×{canvas_h} EMU)",
                        fix_hint="resize or reposition the shape inside the slide",
                    )
                )

        for i, (sid_a, a) in enumerate(bboxes):
            for sid_b, b in bboxes[i + 1 :]:
                area_a = max(1, a[2] * a[3])
                area_b = max(1, b[2] * b[3])
                inter = _intersect_area(a, b)
                if inter / min(area_a, area_b) > _OVERLAP_THRESHOLD:
                    issues.append(
                        ValidationIssue(
                            "bbox_overlap",
                            slide_id,
                            f"{sid_a},{sid_b}",
                            f"shapes overlap by {inter / min(area_a, area_b):.1%}",
                            fix_hint="reposition or resize one of the shapes",
                            severity="minor",
                        )
                    )
    return issues
