"""Tests for slidex IR types."""

import json
import pytest
from slidex.ir import SlideChart, Deck


class TestSlideChart:
    def test_create_from_spec(self):
        spec = {
            "$schema": "https://vega.github.io/schema/vega-lite/v5.json",
            "mark": "bar",
            "data": {"values": [{"x": "A", "y": 1}]},
            "encoding": {
                "x": {"field": "x", "type": "nominal"},
                "y": {"field": "y", "type": "quantitative"},
            },
        }
        chart = SlideChart(spec=spec)
        assert chart.spec["mark"] == "bar"

    def test_title_accessor(self):
        chart = SlideChart(spec={"mark": "bar", "x-slide-title": "Revenue"})
        assert chart.title == "Revenue"

    def test_title_default_empty(self):
        chart = SlideChart(spec={"mark": "bar"})
        assert chart.title == ""

    def test_bullets_accessor(self):
        chart = SlideChart(
            spec={"mark": "bar", "x-slide-bullets": ["Point 1", "Point 2"]}
        )
        assert chart.bullets == ["Point 1", "Point 2"]

    def test_bullets_default_empty(self):
        chart = SlideChart(spec={"mark": "bar"})
        assert chart.bullets == []

    def test_layout_accessor(self):
        layout = {"row": 0, "col": 1, "span": 2}
        chart = SlideChart(spec={"mark": "bar", "x-slide-layout": layout})
        assert chart.layout == layout

    def test_source_ref_accessor(self):
        chart = SlideChart(spec={"mark": "bar", "x-source-ref": "slide:1/chart:2"})
        assert chart.source_ref == "slide:1/chart:2"

    def test_mark_type(self):
        chart = SlideChart(spec={"mark": "line"})
        assert chart.mark == "line"

    def test_mark_type_from_dict(self):
        chart = SlideChart(spec={"mark": {"type": "arc"}})
        assert chart.mark == "arc"

    def test_pure_vegalite_strips_extensions(self):
        spec = {
            "$schema": "https://vega.github.io/schema/vega-lite/v5.json",
            "mark": "bar",
            "x-slide-title": "Revenue",
            "x-slide-bullets": ["Growth"],
            "x-source-ref": "slide:1/chart:1",
        }
        chart = SlideChart(spec=spec)
        pure = chart.pure_vegalite()
        assert "x-slide-title" not in pure
        assert "x-slide-bullets" not in pure
        assert "x-source-ref" not in pure
        assert pure["mark"] == "bar"
        assert pure["$schema"] == spec["$schema"]

    def test_data_values(self):
        data = [{"x": "A", "y": 1}, {"x": "B", "y": 2}]
        chart = SlideChart(spec={"mark": "bar", "data": {"values": data}})
        assert chart.data_values == data

    def test_data_values_empty_when_no_data(self):
        chart = SlideChart(spec={"mark": "bar"})
        assert chart.data_values == []

    def test_json_roundtrip(self):
        spec = {
            "mark": "bar",
            "data": {"values": [{"x": "A", "y": 1}]},
            "x-slide-title": "Test",
        }
        chart = SlideChart(spec=spec)
        json_str = chart.model_dump_json()
        restored = SlideChart.model_validate_json(json_str)
        assert restored.spec == chart.spec


class TestDeck:
    def test_create_empty(self):
        deck = Deck(name="test")
        assert deck.name == "test"
        assert deck.charts == []
        assert deck.source_path == ""

    def test_create_with_charts(self):
        charts = [
            SlideChart(spec={"mark": "bar", "x-slide-title": "Slide 1"}),
            SlideChart(spec={"mark": "line", "x-slide-title": "Slide 2"}),
        ]
        deck = Deck(name="presentation", charts=charts)
        assert len(deck.charts) == 2

    def test_titles(self):
        charts = [
            SlideChart(spec={"mark": "bar", "x-slide-title": "Revenue"}),
            SlideChart(spec={"mark": "line", "x-slide-title": "Costs"}),
            SlideChart(spec={"mark": "bar"}),
        ]
        deck = Deck(name="test", charts=charts)
        assert deck.titles == ["Revenue", "Costs", ""]

    def test_json_roundtrip(self):
        deck = Deck(
            name="test",
            charts=[SlideChart(spec={"mark": "bar", "x-slide-title": "S1"})],
            source_path="/tmp/test.pptx",
        )
        json_str = deck.model_dump_json()
        restored = Deck.model_validate_json(json_str)
        assert restored.name == deck.name
        assert len(restored.charts) == 1
        assert restored.charts[0].title == "S1"
