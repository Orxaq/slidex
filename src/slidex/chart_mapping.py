"""Bidirectional mapping between OOXML chart types and Vega-Lite marks.

Supports the chart types most commonly found in business presentations:
bar/column, line, pie, area, and scatter. Unsupported types return None
so callers can decide on fallback behavior.
"""

from __future__ import annotations

from dataclasses import dataclass

from pptx.enum.chart import XL_CHART_TYPE


@dataclass(frozen=True)
class ChartInfo:
    """Vega-Lite chart info extracted from an OOXML chart type."""

    mark: str
    horizontal: bool = False
    stacked: bool = False


_OOXML_TO_VEGALITE: dict[int, ChartInfo] = {
    XL_CHART_TYPE.COLUMN_CLUSTERED: ChartInfo(mark="bar"),
    XL_CHART_TYPE.COLUMN_STACKED: ChartInfo(mark="bar", stacked=True),
    XL_CHART_TYPE.BAR_CLUSTERED: ChartInfo(mark="bar", horizontal=True),
    XL_CHART_TYPE.BAR_STACKED: ChartInfo(mark="bar", horizontal=True, stacked=True),
    XL_CHART_TYPE.LINE: ChartInfo(mark="line"),
    XL_CHART_TYPE.LINE_MARKERS: ChartInfo(mark="line"),
    XL_CHART_TYPE.PIE: ChartInfo(mark="arc"),
    XL_CHART_TYPE.AREA: ChartInfo(mark="area"),
    XL_CHART_TYPE.AREA_STACKED: ChartInfo(mark="area", stacked=True),
    XL_CHART_TYPE.XY_SCATTER: ChartInfo(mark="point"),
}

_VEGALITE_TO_OOXML: dict[str, int] = {
    "bar": XL_CHART_TYPE.COLUMN_CLUSTERED,
    "line": XL_CHART_TYPE.LINE,
    "arc": XL_CHART_TYPE.PIE,
    "point": XL_CHART_TYPE.XY_SCATTER,
    "area": XL_CHART_TYPE.AREA,
}

SUPPORTED_OOXML_TYPES: frozenset[int] = frozenset(_OOXML_TO_VEGALITE.keys())
SUPPORTED_VEGALITE_MARKS: frozenset[str] = frozenset(_VEGALITE_TO_OOXML.keys())


def ooxml_to_vegalite(chart_type: int) -> ChartInfo | None:
    """Map an OOXML XL_CHART_TYPE to Vega-Lite chart info.

    Returns None if the chart type is not supported.
    """
    return _OOXML_TO_VEGALITE.get(chart_type)


def vegalite_to_ooxml(mark: str) -> int | None:
    """Map a Vega-Lite mark type to the default OOXML chart type.

    Returns None if the mark has no native OOXML equivalent.
    """
    return _VEGALITE_TO_OOXML.get(mark)


def is_supported_ooxml(chart_type: int) -> bool:
    return chart_type in SUPPORTED_OOXML_TYPES


def is_supported_vegalite(mark: str) -> bool:
    return mark in SUPPORTED_VEGALITE_MARKS
