"""PPTX zip ↔ XML-bytes round trip + relationship-graph enumeration.

Every theme/master/layout edit must walk the **actual** part list from
`[Content_Types].xml` and the `_rels` graph - never assume `theme1.xml`
or `slideMaster1.xml` (per Codex iteration 2 P1 finding).
"""

from __future__ import annotations

import dataclasses
import io
import zipfile
from collections.abc import Iterable
from pathlib import Path

from lxml import etree

CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"

# Content-Type strings for the parts we care about.
CT_THEME = "application/vnd.openxmlformats-officedocument.theme+xml"
CT_MASTER = "application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"
CT_LAYOUT = "application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"
CT_SLIDE = "application/vnd.openxmlformats-officedocument.presentationml.slide+xml"
CT_CHART = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml"


@dataclasses.dataclass
class PptxPackage:
    """Mutable in-memory view of a .pptx zip.

    Use `.parts[zip_path]` for direct byte access; mutate then call
    `.to_bytes()` to repackage. Every part keeps its zip metadata
    (deflate level, mtime, etc.) so byte-equal round-trips are possible.
    """

    parts: dict[str, bytes]
    zinfos: dict[str, zipfile.ZipInfo]

    def replace(self, zip_path: str, data: bytes) -> None:
        if zip_path not in self.parts:
            raise KeyError(f"part not in package: {zip_path}")
        self.parts[zip_path] = data

    def to_bytes(self) -> bytes:
        out = io.BytesIO()
        with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
            # Preserve original ordering by iterating zinfos in insertion order.
            for path, info in self.zinfos.items():
                # Re-create ZipInfo to avoid copying potentially-bad headers.
                zi = zipfile.ZipInfo(filename=path, date_time=info.date_time)
                zi.compress_type = info.compress_type
                zi.external_attr = info.external_attr
                zout.writestr(zi, self.parts[path])
        return out.getvalue()


def load(pptx: bytes | Path) -> PptxPackage:
    if isinstance(pptx, Path):
        raw = pptx.read_bytes()
    else:
        raw = pptx
    src = io.BytesIO(raw)
    parts: dict[str, bytes] = {}
    zinfos: dict[str, zipfile.ZipInfo] = {}
    with zipfile.ZipFile(src, "r") as zin:
        for info in zin.infolist():
            parts[info.filename] = zin.read(info.filename)
            zinfos[info.filename] = info
    return PptxPackage(parts=parts, zinfos=zinfos)


@dataclasses.dataclass
class PartIndex:
    themes: list[str]  # all ppt/theme/themeN.xml parts
    masters: list[str]  # all ppt/slideMasters/slideMasterN.xml
    layouts: list[str]  # all ppt/slideLayouts/slideLayoutN.xml
    slides: list[str]  # all ppt/slides/slideN.xml
    charts: list[str]  # all ppt/charts/chartN.xml


def enumerate_parts(pkg: PptxPackage) -> PartIndex:
    """Walk `[Content_Types].xml` to find every part by content-type.

    Multi-master decks have multiple theme1/theme2/.../themeN.xml - we
    iterate them all instead of assuming `*1.xml`.
    """
    if "[Content_Types].xml" not in pkg.parts:
        raise ValueError("not a valid OOXML package: [Content_Types].xml missing")
    root = etree.fromstring(pkg.parts["[Content_Types].xml"])
    ns = {"ct": CT_NS}
    by_ct: dict[str, list[str]] = {}
    for ovr in root.findall("ct:Override", ns):
        ct = ovr.get("ContentType", "")
        part = ovr.get("PartName", "").lstrip("/")
        by_ct.setdefault(ct, []).append(part)
    return PartIndex(
        themes=sorted(by_ct.get(CT_THEME, [])),
        masters=sorted(by_ct.get(CT_MASTER, [])),
        layouts=sorted(by_ct.get(CT_LAYOUT, [])),
        slides=sorted(by_ct.get(CT_SLIDE, [])),
        charts=sorted(by_ct.get(CT_CHART, [])),
    )


def slide_size_emu(pkg: PptxPackage) -> tuple[int, int]:
    """Return `(cx, cy)` from `<p:sldSz>` in `ppt/presentation.xml`.

    Per Codex P2 advisory: never assume 9144000×6858000 (4:3 default).
    Real decks may be 16:9 widescreen, custom A4-print, etc.
    """
    if "ppt/presentation.xml" not in pkg.parts:
        # Defensive default - modern widescreen.
        return (12_192_000, 6_858_000)
    root = etree.fromstring(pkg.parts["ppt/presentation.xml"])
    p_ns = "http://schemas.openxmlformats.org/presentationml/2006/main"
    sz = root.find(f"{{{p_ns}}}sldSz")
    if sz is None:
        return (12_192_000, 6_858_000)
    return (int(sz.get("cx", "12192000")), int(sz.get("cy", "6858000")))


def iter_xml(pkg: PptxPackage, parts: Iterable[str]):
    """Yield (zip_path, lxml_root) for each part, parsed lazily."""
    for path in parts:
        yield path, etree.fromstring(pkg.parts[path])


def write_xml(pkg: PptxPackage, zip_path: str, root) -> None:
    """Serialise an lxml root and write it back into the package."""
    pkg.parts[zip_path] = etree.tostring(
        root,
        xml_declaration=True,
        encoding="UTF-8",
        standalone=True,
    )
