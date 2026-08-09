"""Native PowerPoint chart insertion via python-pptx.

Why python-pptx and not bespoke lxml: python-pptx generates the FULL
chart package - `chartN.xml`, chart rels, `[Content_Types].xml` entries,
**plus** the embedded `ppt/embeddings/Microsoft_Excel_Worksheet.xlsx`
workbook + `c:externalData` link required for `Edit Data` parity in
desktop PowerPoint. Hand-rolling the chart XML alone produces a chart
where right-click → Edit Data is greyed out (Codex iter-2 P1 finding).

This module wraps python-pptx's `slide.shapes.add_chart` with our schema's
`Chart` dataclass + a small lxml post-pass that recolours series strokes
and fills from the theme palette.
"""

from __future__ import annotations

from collections.abc import Iterable

from lxml import etree
from pptx.chart.data import CategoryChartData, XyChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Emu

from ppt_craft.schema import Chart, ChartType

# Map our compact chart names to python-pptx enums. We pick clustered
# variants for bar/line; PowerPoint shows them with the standard ribbon UI.
_TYPE_MAP: dict[ChartType, XL_CHART_TYPE] = {
    "bar": XL_CHART_TYPE.BAR_CLUSTERED,
    "bar_stacked": XL_CHART_TYPE.BAR_STACKED,
    "line": XL_CHART_TYPE.LINE,
    "pie": XL_CHART_TYPE.PIE,
    "doughnut": XL_CHART_TYPE.DOUGHNUT,
    "scatter": XL_CHART_TYPE.XY_SCATTER,
    "area": XL_CHART_TYPE.AREA,
}


def add_chart_to_slide(
    slide, *, spec: Chart, x_emu: int, y_emu: int, cx_emu: int, cy_emu: int, palette: Iterable[str] | None = None
):
    """Add a native editable chart at the given EMU bbox.

    `palette` is an iterable of "RRGGBB" hex strings (no #); each series
    is recoloured in order. Falls back to python-pptx defaults if None.
    Returns the inserted `GraphicFrame` shape.
    """
    chart_type = _TYPE_MAP.get(spec.type)
    if chart_type is None:
        raise ValueError(f"unsupported chart type: {spec.type}")

    if spec.type == "scatter":
        data = XyChartData()
        # First series acts as X; rest as Y. POC keeps it simple.
        for s in spec.series:
            chart_series = data.add_series(s.name)
            for i, val in enumerate(s.values):
                chart_series.add_data_point(float(i), float(val))
    else:
        data = CategoryChartData()
        data.categories = spec.categories
        for s in spec.series:
            data.add_series(s.name, [float(v) for v in s.values])

    graphic_frame = slide.shapes.add_chart(
        chart_type,
        Emu(x_emu),
        Emu(y_emu),
        Emu(cx_emu),
        Emu(cy_emu),
        data,
    )
    chart = graphic_frame.chart
    if spec.title:
        chart.has_title = True
        chart.chart_title.text_frame.text = spec.title

    if palette is not None:
        _recolour_series(chart, palette)
    return graphic_frame


# ── Theme-aware recolour pass ─────────────────────────────────────────


_C_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
_A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"


def _recolour_series(chart, palette: Iterable[str]) -> None:
    """Set each series' solidFill to the corresponding palette colour.

    Operates on the chart's XML directly (`<c:ser>` → `<c:spPr>`) since
    python-pptx's high-level series.format.fill loses some chart types.
    """
    chart_xml = chart._chartSpace
    series = chart_xml.findall(f".//{{{_C_NS}}}ser")
    palette_list = list(palette)
    for i, ser in enumerate(series):
        if i >= len(palette_list):
            break
        hex_rgb = palette_list[i].lstrip("#").upper()
        # Drop any existing spPr so our colour wins.
        for old in ser.findall(f"{{{_C_NS}}}spPr"):
            ser.remove(old)
        sppr = etree.SubElement(ser, f"{{{_C_NS}}}spPr")
        fill = etree.SubElement(sppr, f"{{{_A_NS}}}solidFill")
        srgb = etree.SubElement(fill, f"{{{_A_NS}}}srgbClr")
        srgb.set("val", hex_rgb)
