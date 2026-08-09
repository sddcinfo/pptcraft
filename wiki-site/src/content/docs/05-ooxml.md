---
title: "OOXML Manipulation"
---

The OOXML editing primitives in `ppt_craft` provide a low-level, direct manipulation layer for PowerPoint files, bypassing high-level abstractions to ensure byte-equal round-trips and full feature parity with desktop PowerPoint <sup class="cite" data-ref="cite-src-1" title="src/ppt_craft/ooxml/__init__.py L1-6">1</sup>. This package operates by loading the `.pptx` as a mutable in-memory ZIP archive, enumerating parts via `[Content_Types].xml` to avoid hardcoded path assumptions, and applying surgical XML mutations using `lxml` <sup class="cite" data-ref="cite-src-2" title="src/ppt_craft/ooxml/unpack.py L1-120">2</sup>. It handles slide geometry, text content, native chart insertion, and theme properties while enforcing strict validation against geometry bounds and placeholder residue <sup class="cite" data-ref="cite-src-1" title="src/ppt_craft/ooxml/__init__.py L1-6">1</sup>.

## Package Loading and Part Enumeration

The core entry point is `load()`, which reads a `.pptx` file into a `PptxPackage` dataclass containing two dictionaries: `parts` (mapping zip paths to raw bytes) and `zinfos` (preserving original `ZipInfo` metadata like compression level and modification time) <sup class="cite" data-ref="cite-src-2" title="src/ppt_craft/ooxml/unpack.py L1-120">2</sup>. This structure allows for `replace()` operations and `to_bytes()` repackaging that maintains byte-equal fidelity.

Crucially, the system never assumes standard part names like `theme1.xml` or `slideMaster1.xml`. Instead, `enumerate_parts()` parses `[Content_Types].xml` to dynamically discover all themes, masters, layouts, slides, and charts. This is vital for multi-master decks where multiple theme files exist.



Slide geometry is not assumed; `slide_size_emu()` explicitly reads `<p:sldSz>` from `ppt/presentation.xml` to determine canvas dimensions in EMUs, falling back to widescreen defaults only if the element is missing.

## Surgical Slide and Shape Editing

Slide editing is handled in `slide_edit.py`, which operates directly on `lxml` roots in-place <sup class="cite" data-ref="cite-src-3" title="src/ppt_craft/ooxml/slide_edit.py L1-120">3</sup>. Shapes are located by their `id` attribute via `find_shape_by_id()`, searching `<p:sp>`, `<p:graphicFrame>`, and `<p:pic>` elements.

Text manipulation is granular. `apply_paragraphs()` replaces the entire text body of a shape, preserving `<a:bodyPr>` and `<a:lstStyle>` while nuking existing `<a:p>` elements. It constructs runs with specific formatting (bold, italic, size, color) using `_build_run_xml()`. For targeted updates, `set_run_text()` allows in-place modification of specific `<a:t>` elements by paragraph and run index.

Geometry manipulation is achieved via `move_shape()`, which sets `<a:off>` (position) and `<a:ext>` (size) attributes within the shape's `<a:xfrm>` element. `shape_bbox_emu()` retrieves the current bounding box `(x, y, cx, cy)` for layout calculations.

## Native Chart Insertion

Chart handling in `charts.py` delegates to `python-pptx` rather than hand-rolling XML <sup class="cite" data-ref="cite-src-4" title="src/ppt_craft/ooxml/charts.py L1-110">4</sup>. This is because bespoke lxml generation fails to produce the embedded Excel workbook and `c:externalData` link required for the "Edit Data" feature in desktop PowerPoint.

`add_chart_to_slide()` maps compact chart types (e.g., "bar", "scatter") to `python-pptx` enums and inserts the chart at specified EMU coordinates. It supports scatter plots using `XyChartData` and other types using `CategoryChartData`.

After insertion, `_recolour_series()` performs a post-pass on the chart's XML (`<c:ser>` elements) to apply theme palette colors directly to `<a:solidFill>` elements, bypassing `python-pptx`'s high-level formatting which may lose style for certain chart types.

## Theme and Font Modification

Theme editing in `theme_edit.py` ensures that palette and font changes are applied to **all** theme parts in the deck, not just `theme1.xml` <sup class="cite" data-ref="cite-src-5" title="src/ppt_craft/ooxml/theme_edit.py L1-69">5</sup>. This addresses a previous failure mode where multi-master decks were partially updated.

`set_palette()` iterates through all theme parts found by `enumerate_parts()`, locating `<a:clrScheme>` and rewriting slot values (e.g., "dk1", "accent1") to the provided hex palette. It normalizes existing color definitions to `<a:srgbClr>`.

`set_fonts()` similarly iterates through theme parts to update `<a:fontScheme>`, modifying `<a:latin>` typeface attributes for both major (heading) and minor (body) fonts.

## Validation and Geometry Checks

The `validate.py` module provides geometry and placeholder validation without requiring a LibreOffice round-trip <sup class="cite" data-ref="cite-src-6" title="src/ppt_craft/ooxml/validate.py L1-120">6</sup>. It uses the deck-specific slide size from `slide_size_emu()` as the boundary for all checks.

`validate_pptx()` iterates through all slides and shapes, checking for:
1.  **Placeholder Residue:** Text matching patterns like "click to add" or "lorem ipsum".
2.  **Out-of-Bounds Shapes:** Shapes whose bounding box extends beyond the slide canvas dimensions.
3.  **Shape Overlaps:** Shapes intersecting by more than 5% of the smaller shape's area.

It returns a list of `ValidationIssue` objects detailing the code, slide ID, shape ID, message, and fix hints.

<div class="cite-sources" hidden>
<div class="cite-src" id="cite-src-1" data-cite="src/ppt_craft/ooxml/__init__.py@eff1dec40112#L1-6:ce91ddc9">
<div class="cite-src-hd">src/ppt_craft/ooxml/__init__.py L1-6</div>
<pre><code>&quot;&quot;&quot;OOXML editing primitives (unpack / slide / theme / master / charts / validate).&#10;&#10;See plan §P3 - OOXML editing core. This sub-package is the heart of the&#10;&quot;Claude edits OOXML directly&quot; parity path.&#10;&quot;&quot;&quot;&#10;</code></pre>
</div>
<div class="cite-src" id="cite-src-2" data-cite="src/ppt_craft/ooxml/unpack.py@eff1dec40112#L1-120:b0cd79e4">
<div class="cite-src-hd">src/ppt_craft/ooxml/unpack.py L1-120 (showing 40 of 120)</div>
<pre><code>&quot;&quot;&quot;PPTX zip ↔ XML-bytes round trip + relationship-graph enumeration.&#10;&#10;Every theme/master/layout edit must walk the **actual** part list from&#10;`[Content_Types].xml` and the `_rels` graph - never assume `theme1.xml`&#10;or `slideMaster1.xml` (per Codex iteration 2 P1 finding).&#10;&quot;&quot;&quot;&#10;&#10;from __future__ import annotations&#10;&#10;import dataclasses&#10;import io&#10;import zipfile&#10;from collections.abc import Iterable&#10;from pathlib import Path&#10;&#10;from lxml import etree&#10;&#10;CT_NS = &quot;http://schemas.openxmlformats.org/package/2006/content-types&quot;&#10;REL_NS = &quot;http://schemas.openxmlformats.org/package/2006/relationships&quot;&#10;&#10;# Content-Type strings for the parts we care about.&#10;CT_THEME = &quot;application/vnd.openxmlformats-officedocument.theme+xml&quot;&#10;CT_MASTER = &quot;application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml&quot;&#10;CT_LAYOUT = &quot;application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml&quot;&#10;CT_SLIDE = &quot;application/vnd.openxmlformats-officedocument.presentationml.slide+xml&quot;&#10;CT_CHART = &quot;application/vnd.openxmlformats-officedocument.drawingml.chart+xml&quot;&#10;&#10;&#10;@dataclasses.dataclass&#10;class PptxPackage:&#10;    &quot;&quot;&quot;Mutable in-memory view of a .pptx zip.&#10;&#10;    Use `.parts[zip_path]` for direct byte access; mutate then call&#10;    `.to_bytes()` to repackage. Every part keeps its zip metadata&#10;    (deflate level, mtime, etc.) so byte-equal round-trips are possible.&#10;    &quot;&quot;&quot;&#10;&#10;    parts: dict[str, bytes]&#10;    zinfos: dict[str, zipfile.ZipInfo]&#10;</code></pre>
</div>
<div class="cite-src" id="cite-src-3" data-cite="src/ppt_craft/ooxml/slide_edit.py@eff1dec40112#L1-120:72e1f4f3">
<div class="cite-src-hd">src/ppt_craft/ooxml/slide_edit.py L1-120 (showing 40 of 120)</div>
<pre><code>&quot;&quot;&quot;Surgical mutators on `ppt/slides/slideN.xml`.&#10;&#10;Operates on lxml roots in-place; callers wrap with `unpack.write_xml(pkg, path, root)`.&#10;&quot;&quot;&quot;&#10;&#10;from __future__ import annotations&#10;&#10;from collections.abc import Iterable&#10;&#10;from lxml import etree&#10;&#10;from ppt_craft.schema import Paragraph, Run&#10;&#10;A_NS = &quot;http://schemas.openxmlformats.org/drawingml/2006/main&quot;&#10;P_NS = &quot;http://schemas.openxmlformats.org/presentationml/2006/main&quot;&#10;&#10;&#10;def _A(tag: str) -&gt; str:&#10;    return f&quot;{{{A_NS}}}{tag}&quot;&#10;&#10;&#10;def _P(tag: str) -&gt; str:&#10;    return f&quot;{{{P_NS}}}{tag}&quot;&#10;&#10;&#10;def find_shape_by_id(slide_root, shape_id: str):&#10;    &quot;&quot;&quot;Locate a `&lt;p:sp&gt;` (or `&lt;p:graphicFrame&gt;`/`&lt;p:pic&gt;`) by `id` attr.&quot;&quot;&quot;&#10;    for sp in slide_root.iter(_P(&quot;sp&quot;), _P(&quot;graphicFrame&quot;), _P(&quot;pic&quot;)):&#10;        nv = sp.find(f&quot;.//{_P(&#x27;cNvPr&#x27;)}&quot;)&#10;        if nv is not None and nv.get(&quot;id&quot;) == shape_id:&#10;            return sp&#10;    return None&#10;&#10;&#10;def get_shape_text(shape) -&gt; str:&#10;    &quot;&quot;&quot;Concatenate every `&lt;a:t&gt;` text inside the shape&#x27;s text body.&quot;&quot;&quot;&#10;    if shape is None:&#10;        return &quot;&quot;&#10;    parts: list[str] = []&#10;    for t in shape.iter(_A(&quot;t&quot;)):</code></pre>
</div>
<div class="cite-src" id="cite-src-4" data-cite="src/ppt_craft/ooxml/charts.py@eff1dec40112#L1-110:7867e0fd">
<div class="cite-src-hd">src/ppt_craft/ooxml/charts.py L1-110 (showing 40 of 110)</div>
<pre><code>&quot;&quot;&quot;Native PowerPoint chart insertion via python-pptx.&#10;&#10;Why python-pptx and not bespoke lxml: python-pptx generates the FULL&#10;chart package - `chartN.xml`, chart rels, `[Content_Types].xml` entries,&#10;**plus** the embedded `ppt/embeddings/Microsoft_Excel_Worksheet.xlsx`&#10;workbook + `c:externalData` link required for `Edit Data` parity in&#10;desktop PowerPoint. Hand-rolling the chart XML alone produces a chart&#10;where right-click → Edit Data is greyed out (Codex iter-2 P1 finding).&#10;&#10;This module wraps python-pptx&#x27;s `slide.shapes.add_chart` with our schema&#x27;s&#10;`Chart` dataclass + a small lxml post-pass that recolours series strokes&#10;and fills from the theme palette.&#10;&quot;&quot;&quot;&#10;&#10;from __future__ import annotations&#10;&#10;from collections.abc import Iterable&#10;&#10;from lxml import etree&#10;from pptx.chart.data import CategoryChartData, XyChartData&#10;from pptx.enum.chart import XL_CHART_TYPE&#10;from pptx.util import Emu&#10;&#10;from ppt_craft.schema import Chart, ChartType&#10;&#10;# Map our compact chart names to python-pptx enums. We pick clustered&#10;# variants for bar/line; PowerPoint shows them with the standard ribbon UI.&#10;_TYPE_MAP: dict[ChartType, XL_CHART_TYPE] = {&#10;    &quot;bar&quot;: XL_CHART_TYPE.BAR_CLUSTERED,&#10;    &quot;bar_stacked&quot;: XL_CHART_TYPE.BAR_STACKED,&#10;    &quot;line&quot;: XL_CHART_TYPE.LINE,&#10;    &quot;pie&quot;: XL_CHART_TYPE.PIE,&#10;    &quot;doughnut&quot;: XL_CHART_TYPE.DOUGHNUT,&#10;    &quot;scatter&quot;: XL_CHART_TYPE.XY_SCATTER,&#10;    &quot;area&quot;: XL_CHART_TYPE.AREA,&#10;}&#10;&#10;&#10;def add_chart_to_slide(&#10;    slide, *, spec: Chart, x_emu: int, y_emu: int, cx_emu: int, cy_emu: int, palette: Iterable[str] | None = None</code></pre>
</div>
<div class="cite-src" id="cite-src-5" data-cite="src/ppt_craft/ooxml/theme_edit.py@eff1dec40112#L1-69:c7447ce0">
<div class="cite-src-hd">src/ppt_craft/ooxml/theme_edit.py L1-69 (showing 40 of 69)</div>
<pre><code>&quot;&quot;&quot;Theme palette + font rewrites - applied to EVERY ppt/theme/*.xml part.&#10;&#10;Multi-master decks have multiple theme parts (theme1.xml, theme2.xml, …).&#10;The previous &quot;edit theme1.xml&quot; shortcut from Codex iter-2 P1 silently&#10;missed the other masters; we now walk the part index from&#10;[Content_Types].xml and rewrite every one.&#10;&quot;&quot;&quot;&#10;&#10;from __future__ import annotations&#10;&#10;from collections.abc import Mapping&#10;&#10;from lxml import etree&#10;&#10;from ppt_craft.ooxml.unpack import PptxPackage, enumerate_parts, iter_xml, write_xml&#10;&#10;A_NS = &quot;http://schemas.openxmlformats.org/drawingml/2006/main&quot;&#10;&#10;&#10;def _A(tag: str) -&gt; str:&#10;    return f&quot;{{{A_NS}}}{tag}&quot;&#10;&#10;&#10;def set_palette(pkg: PptxPackage, palette: Mapping[str, str]) -&gt; int:&#10;    &quot;&quot;&quot;Rewrite `&lt;a:clrScheme&gt;` slots across every theme part.&#10;&#10;    `palette` keys are slot names (&quot;dk1&quot;, &quot;lt1&quot;, &quot;accent1&quot;…), values are&#10;    &quot;RRGGBB&quot; hex (no #). Returns count of theme parts updated.&#10;    &quot;&quot;&quot;&#10;    idx = enumerate_parts(pkg)&#10;    touched = 0&#10;    for path, root in iter_xml(pkg, idx.themes):&#10;        clr_scheme = root.find(f&quot;.//{_A(&#x27;themeElements&#x27;)}/{_A(&#x27;clrScheme&#x27;)}&quot;)&#10;        if clr_scheme is None:&#10;            continue&#10;        for slot, hex_rgb in palette.items():&#10;            slot_elem = clr_scheme.find(_A(slot))&#10;            if slot_elem is None:&#10;                continue&#10;            # Slots may carry &lt;a:srgbClr&gt; OR &lt;a:sysClr&gt;; normalise to srgbClr.</code></pre>
</div>
<div class="cite-src" id="cite-src-6" data-cite="src/ppt_craft/ooxml/validate.py@eff1dec40112#L1-120:b82d15eb">
<div class="cite-src-hd">src/ppt_craft/ooxml/validate.py L1-120 (showing 40 of 120)</div>
<pre><code>&quot;&quot;&quot;Geometry / contrast / placeholder validators (lxml only, no LO round-trip).&#10;&#10;Per-deck `&lt;p:sldSz&gt;` is read once and used as the bounds - we never assume&#10;the 4:3 default (Codex iter-3 advisory).&#10;&quot;&quot;&quot;&#10;&#10;from __future__ import annotations&#10;&#10;import dataclasses&#10;import re&#10;from pathlib import Path&#10;&#10;from lxml import etree&#10;&#10;from ppt_craft.ooxml.unpack import enumerate_parts, load, slide_size_emu&#10;&#10;A_NS = &quot;http://schemas.openxmlformats.org/drawingml/2006/main&quot;&#10;P_NS = &quot;http://schemas.openxmlformats.org/presentationml/2006/main&quot;&#10;&#10;&#10;def _A(tag: str) -&gt; str:&#10;    return f&quot;{{{A_NS}}}{tag}&quot;&#10;&#10;&#10;def _P(tag: str) -&gt; str:&#10;    return f&quot;{{{P_NS}}}{tag}&quot;&#10;&#10;&#10;@dataclasses.dataclass&#10;class ValidationIssue:&#10;    code: str&#10;    slide_id: str&#10;    shape_id: str | None&#10;    message: str&#10;    fix_hint: str | None = None&#10;    severity: str = &quot;major&quot;  # info | minor | major | blocker&#10;&#10;&#10;_OVERLAP_THRESHOLD = 0.05  # flag if intersection &gt; 5% of smaller shape area&#10;# Loose heuristic - no word boundaries because PowerPoint placeholders</code></pre>
</div>
</div>

