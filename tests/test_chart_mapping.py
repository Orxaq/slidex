"""Tests for OOXML <-> Vega-Lite chart type mapping."""

import pytest
from pptx.enum.chart import XL_CHART_TYPE

from slidex.chart_mapping import (
    ChartInfo,
    ooxml_to_vegalite,
    vegalite_to_ooxml,
    is_supported_ooxml,
    is_supported_vegalite,
    SUPPORTED_OOXML_TYPES,
    SUPPORTED_VEGALITE_MARKS,
)


class TestOoxmlToVegalite:
    def test_column_clustered(self):
        info = ooxml_to_vegalite(XL_CHART_TYPE.COLUMN_CLUSTERED)
        assert info.mark == "bar"
        assert info.horizontal is False
        assert info.stacked is False

    def test_column_stacked(self):
        info = ooxml_to_vegalite(XL_CHART_TYPE.COLUMN_STACKED)
        assert info.mark == "bar"
        assert info.stacked is True

    def test_bar_clustered_is_horizontal(self):
        info = ooxml_to_vegalite(XL_CHART_TYPE.BAR_CLUSTERED)
        assert info.mark == "bar"
        assert info.horizontal is True

    def test_line(self):
        info = ooxml_to_vegalite(XL_CHART_TYPE.LINE)
        assert info.mark == "line"

    def test_line_markers(self):
        info = ooxml_to_vegalite(XL_CHART_TYPE.LINE_MARKERS)
        assert info.mark == "line"

    def test_pie(self):
        info = ooxml_to_vegalite(XL_CHART_TYPE.PIE)
        assert info.mark == "arc"

    def test_area(self):
        info = ooxml_to_vegalite(XL_CHART_TYPE.AREA)
        assert info.mark == "area"

    def test_area_stacked(self):
        info = ooxml_to_vegalite(XL_CHART_TYPE.AREA_STACKED)
        assert info.mark == "area"
        assert info.stacked is True

    def test_xy_scatter(self):
        info = ooxml_to_vegalite(XL_CHART_TYPE.XY_SCATTER)
        assert info.mark == "point"

    def test_unsupported_returns_none(self):
        assert ooxml_to_vegalite(XL_CHART_TYPE.DOUGHNUT) is None


class TestVegaliteToOoxml:
    def test_bar(self):
        assert vegalite_to_ooxml("bar") == XL_CHART_TYPE.COLUMN_CLUSTERED

    def test_line(self):
        assert vegalite_to_ooxml("line") == XL_CHART_TYPE.LINE

    def test_arc(self):
        assert vegalite_to_ooxml("arc") == XL_CHART_TYPE.PIE

    def test_point(self):
        assert vegalite_to_ooxml("point") == XL_CHART_TYPE.XY_SCATTER

    def test_area(self):
        assert vegalite_to_ooxml("area") == XL_CHART_TYPE.AREA

    def test_unsupported_returns_none(self):
        assert vegalite_to_ooxml("rect") is None
        assert vegalite_to_ooxml("geoshape") is None


class TestSupportChecks:
    def test_supported_ooxml_types(self):
        assert XL_CHART_TYPE.COLUMN_CLUSTERED in SUPPORTED_OOXML_TYPES
        assert XL_CHART_TYPE.LINE in SUPPORTED_OOXML_TYPES

    def test_supported_vegalite_marks(self):
        assert "bar" in SUPPORTED_VEGALITE_MARKS
        assert "line" in SUPPORTED_VEGALITE_MARKS
        assert "arc" in SUPPORTED_VEGALITE_MARKS

    def test_is_supported_ooxml(self):
        assert is_supported_ooxml(XL_CHART_TYPE.COLUMN_CLUSTERED) is True
        assert is_supported_ooxml(XL_CHART_TYPE.DOUGHNUT) is False

    def test_is_supported_vegalite(self):
        assert is_supported_vegalite("bar") is True
        assert is_supported_vegalite("geoshape") is False
