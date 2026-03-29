"""Tests for PowerPoint output generation."""

from __future__ import annotations

from pathlib import Path

import pytest
from pptx import Presentation
from pptx.enum.chart import XL_CHART_TYPE

from slidex.generate.pptx_out import generate_pptx
from slidex.ir import Deck, SlideChart


@pytest.fixture
def bar_deck() -> Deck:
    return Deck(
        name="bar_test",
        charts=[SlideChart(spec={
            "$schema": "https://vega.github.io/schema/vega-lite/v5.json",
            "mark": "bar",
            "data": {"values": [
                {"category": "Q1", "Revenue": 100},
                {"category": "Q2", "Revenue": 200},
                {"category": "Q3", "Revenue": 300},
            ]},
            "encoding": {
                "x": {"field": "category", "type": "nominal"},
                "y": {"field": "Revenue", "type": "quantitative"},
            },
            "x-slide-title": "Revenue by Quarter",
        })],
    )


@pytest.fixture
def multi_type_deck() -> Deck:
    return Deck(
        name="multi_type",
        charts=[
            SlideChart(spec={
                "mark": "bar",
                "data": {"values": [{"category": "A", "val": 1}]},
                "encoding": {
                    "x": {"field": "category", "type": "nominal"},
                    "y": {"field": "val", "type": "quantitative"},
                },
                "x-slide-title": "Bar Chart",
            }),
            SlideChart(spec={
                "mark": "line",
                "data": {"values": [
                    {"category": "Jan", "val": 10},
                    {"category": "Feb", "val": 20},
                ]},
                "encoding": {
                    "x": {"field": "category", "type": "nominal"},
                    "y": {"field": "val", "type": "quantitative"},
                },
                "x-slide-title": "Line Chart",
            }),
        ],
    )


class TestGeneratePptx:
    def test_creates_file(self, bar_deck: Deck, tmp_path: Path):
        out = tmp_path / "output.pptx"
        generate_pptx(bar_deck, output=out)
        assert out.exists()

    def test_file_is_valid_pptx(self, bar_deck: Deck, tmp_path: Path):
        out = tmp_path / "output.pptx"
        generate_pptx(bar_deck, output=out)
        prs = Presentation(str(out))
        assert len(prs.slides) == 1

    def test_slide_has_chart(self, bar_deck: Deck, tmp_path: Path):
        out = tmp_path / "output.pptx"
        generate_pptx(bar_deck, output=out)
        prs = Presentation(str(out))
        slide = prs.slides[0]
        chart_shapes = [s for s in slide.shapes if s.has_chart]
        assert len(chart_shapes) == 1

    def test_chart_type_is_column(self, bar_deck: Deck, tmp_path: Path):
        out = tmp_path / "output.pptx"
        generate_pptx(bar_deck, output=out)
        prs = Presentation(str(out))
        chart = next(s for s in prs.slides[0].shapes if s.has_chart).chart
        assert chart.chart_type == XL_CHART_TYPE.COLUMN_CLUSTERED

    def test_chart_has_correct_categories(self, bar_deck: Deck, tmp_path: Path):
        out = tmp_path / "output.pptx"
        generate_pptx(bar_deck, output=out)
        prs = Presentation(str(out))
        chart = next(s for s in prs.slides[0].shapes if s.has_chart).chart
        cats = [str(c) for c in chart.plots[0].categories]
        assert cats == ["Q1", "Q2", "Q3"]

    def test_chart_has_correct_values(self, bar_deck: Deck, tmp_path: Path):
        out = tmp_path / "output.pptx"
        generate_pptx(bar_deck, output=out)
        prs = Presentation(str(out))
        chart = next(s for s in prs.slides[0].shapes if s.has_chart).chart
        values = list(chart.plots[0].series[0].values)
        assert values == [100.0, 200.0, 300.0]

    def test_slide_has_title(self, bar_deck: Deck, tmp_path: Path):
        out = tmp_path / "output.pptx"
        generate_pptx(bar_deck, output=out)
        prs = Presentation(str(out))
        slide = prs.slides[0]
        texts = [s.text_frame.text for s in slide.shapes if s.has_text_frame]
        assert any("Revenue by Quarter" in t for t in texts)


class TestGeneratePptxMultiSlide:
    def test_creates_correct_slide_count(self, multi_type_deck: Deck, tmp_path: Path):
        out = tmp_path / "output.pptx"
        generate_pptx(multi_type_deck, output=out)
        prs = Presentation(str(out))
        assert len(prs.slides) == 2

    def test_second_slide_is_line(self, multi_type_deck: Deck, tmp_path: Path):
        out = tmp_path / "output.pptx"
        generate_pptx(multi_type_deck, output=out)
        prs = Presentation(str(out))
        chart = next(s for s in prs.slides[1].shapes if s.has_chart).chart
        assert chart.chart_type == XL_CHART_TYPE.LINE


class TestGeneratePptxUnsupported:
    def test_unsupported_mark_gets_placeholder(self, tmp_path: Path):
        deck = Deck(name="unsupported", charts=[SlideChart(spec={
            "mark": "nonexistent_type",
            "data": {"values": []},
            "encoding": {},
            "x-slide-title": "Map",
        })])
        out = tmp_path / "output.pptx"
        generate_pptx(deck, output=out)
        prs = Presentation(str(out))
        assert len(prs.slides) == 1
        texts = [
            s.text_frame.text
            for s in prs.slides[0].shapes
            if s.has_text_frame
        ]
        assert any("not supported" in t.lower() for t in texts)


class TestGeneratePptxPie:
    @pytest.fixture
    def pie_deck(self) -> Deck:
        return Deck(
            name="pie_test",
            charts=[SlideChart(spec={
                "mark": {"type": "arc"},
                "data": {"values": [
                    {"category": "A", "value": 45},
                    {"category": "B", "value": 35},
                    {"category": "C", "value": 20},
                ]},
                "encoding": {
                    "theta": {"field": "value", "type": "quantitative"},
                    "color": {"field": "category", "type": "nominal"},
                },
                "x-slide-title": "Market Share",
            })],
        )

    def test_pie_creates_chart(self, pie_deck: Deck, tmp_path: Path):
        out = tmp_path / "output.pptx"
        generate_pptx(pie_deck, output=out)
        prs = Presentation(str(out))
        chart_shapes = [s for s in prs.slides[0].shapes if s.has_chart]
        assert len(chart_shapes) == 1

    def test_pie_chart_type(self, pie_deck: Deck, tmp_path: Path):
        out = tmp_path / "output.pptx"
        generate_pptx(pie_deck, output=out)
        prs = Presentation(str(out))
        chart = next(s for s in prs.slides[0].shapes if s.has_chart).chart
        assert chart.chart_type == XL_CHART_TYPE.PIE

    def test_pie_has_correct_categories(self, pie_deck: Deck, tmp_path: Path):
        out = tmp_path / "output.pptx"
        generate_pptx(pie_deck, output=out)
        prs = Presentation(str(out))
        chart = next(s for s in prs.slides[0].shapes if s.has_chart).chart
        cats = [str(c) for c in chart.plots[0].categories]
        assert cats == ["A", "B", "C"]


class TestGeneratePptxMultiSeries:
    @pytest.fixture
    def multi_series_deck(self) -> Deck:
        return Deck(
            name="multi_series_test",
            charts=[SlideChart(spec={
                "mark": "bar",
                "data": {"values": [
                    {"category": "Q1", "series": "Revenue", "value": 100},
                    {"category": "Q1", "series": "Cost", "value": 60},
                    {"category": "Q2", "series": "Revenue", "value": 200},
                    {"category": "Q2", "series": "Cost", "value": 120},
                ]},
                "encoding": {
                    "x": {"field": "category", "type": "nominal"},
                    "y": {"field": "value", "type": "quantitative"},
                    "color": {"field": "series", "type": "nominal"},
                },
                "x-slide-title": "Revenue vs Cost",
            })],
        )

    def test_multi_series_creates_chart(self, multi_series_deck: Deck, tmp_path: Path):
        out = tmp_path / "output.pptx"
        generate_pptx(multi_series_deck, output=out)
        prs = Presentation(str(out))
        chart_shapes = [s for s in prs.slides[0].shapes if s.has_chart]
        assert len(chart_shapes) == 1

    def test_multi_series_has_two_series(self, multi_series_deck: Deck, tmp_path: Path):
        out = tmp_path / "output.pptx"
        generate_pptx(multi_series_deck, output=out)
        prs = Presentation(str(out))
        chart = next(s for s in prs.slides[0].shapes if s.has_chart).chart
        assert len(chart.plots[0].series) == 2

    def test_multi_series_categories(self, multi_series_deck: Deck, tmp_path: Path):
        out = tmp_path / "output.pptx"
        generate_pptx(multi_series_deck, output=out)
        prs = Presentation(str(out))
        chart = next(s for s in prs.slides[0].shapes if s.has_chart).chart
        cats = [str(c) for c in chart.plots[0].categories]
        assert cats == ["Q1", "Q2"]


class TestGeneratePptxHorizontalBar:
    def test_horizontal_bar_creates_chart(self, tmp_path: Path):
        deck = Deck(
            name="horizontal_test",
            charts=[SlideChart(spec={
                "mark": "bar",
                "data": {"values": [
                    {"category": "A", "value": 10},
                    {"category": "B", "value": 20},
                ]},
                "encoding": {
                    "y": {"field": "category", "type": "nominal"},
                    "x": {"field": "value", "type": "quantitative"},
                },
                "x-slide-title": "Horizontal Bar",
            })],
        )
        out = tmp_path / "output.pptx"
        generate_pptx(deck, output=out)
        prs = Presentation(str(out))
        chart_shapes = [s for s in prs.slides[0].shapes if s.has_chart]
        assert len(chart_shapes) == 1


class TestGeneratePptxEmptyData:
    def test_empty_data_no_crash(self, tmp_path: Path):
        deck = Deck(
            name="empty_data",
            charts=[SlideChart(spec={
                "mark": "bar",
                "data": {"values": []},
                "encoding": {
                    "x": {"field": "category", "type": "nominal"},
                    "y": {"field": "value", "type": "quantitative"},
                },
                "x-slide-title": "Empty",
            })],
        )
        out = tmp_path / "output.pptx"
        generate_pptx(deck, output=out)
        prs = Presentation(str(out))
        assert len(prs.slides) == 1


class TestGeneratePptxEmpty:
    def test_empty_deck(self, tmp_path: Path):
        deck = Deck(name="empty")
        out = tmp_path / "output.pptx"
        generate_pptx(deck, output=out)
        prs = Presentation(str(out))
        assert len(prs.slides) == 0
