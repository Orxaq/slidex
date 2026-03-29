"""Tests for Dash application generation."""

from __future__ import annotations

from pathlib import Path

import pytest

from slidex.generate.dash_app import generate_dash
from slidex.ir import Deck, SlideChart


@pytest.fixture
def sample_deck() -> Deck:
    return Deck(
        name="quarterly_review",
        charts=[
            SlideChart(spec={
                "$schema": "https://vega.github.io/schema/vega-lite/v5.json",
                "mark": "bar",
                "data": {"values": [
                    {"category": "Q1", "Revenue": 100},
                    {"category": "Q2", "Revenue": 200},
                ]},
                "encoding": {
                    "x": {"field": "category", "type": "nominal"},
                    "y": {"field": "Revenue", "type": "quantitative"},
                },
                "x-slide-title": "Revenue Overview",
                "x-slide-bullets": ["Revenue doubled in Q2"],
            }),
        ],
    )


class TestGenerateDash:
    def test_returns_string(self, sample_deck: Deck):
        result = generate_dash(sample_deck)
        assert isinstance(result, str)

    def test_is_valid_python(self, sample_deck: Deck):
        result = generate_dash(sample_deck)
        compile(result, "<dash_app>", "exec")

    def test_imports_dash(self, sample_deck: Deck):
        result = generate_dash(sample_deck)
        assert "from dash import" in result

    def test_imports_plotly(self, sample_deck: Deck):
        result = generate_dash(sample_deck)
        assert "plotly" in result

    def test_has_app_layout(self, sample_deck: Deck):
        result = generate_dash(sample_deck)
        assert "app.layout" in result

    def test_has_slide_title(self, sample_deck: Deck):
        result = generate_dash(sample_deck)
        assert "Revenue Overview" in result

    def test_has_bullets(self, sample_deck: Deck):
        result = generate_dash(sample_deck)
        assert "Revenue doubled in Q2" in result

    def test_has_figure(self, sample_deck: Deck):
        result = generate_dash(sample_deck)
        assert "px.bar" in result

    def test_has_run_guard(self, sample_deck: Deck):
        result = generate_dash(sample_deck)
        assert 'if __name__ == "__main__"' in result

    def test_write_to_file(self, sample_deck: Deck, tmp_path: Path):
        out = tmp_path / "app.py"
        generate_dash(sample_deck, output=out)
        assert out.exists()
        content = out.read_text()
        compile(content, str(out), "exec")


class TestGenerateDashChartTypes:
    def test_line_chart(self):
        deck = Deck(name="test", charts=[SlideChart(spec={
            "mark": "line",
            "data": {"values": [{"x": "A", "y": 1}]},
            "encoding": {
                "x": {"field": "x", "type": "nominal"},
                "y": {"field": "y", "type": "quantitative"},
            },
            "x-slide-title": "Trends",
        })])
        result = generate_dash(deck)
        assert "px.line" in result

    def test_pie_chart(self):
        deck = Deck(name="test", charts=[SlideChart(spec={
            "mark": {"type": "arc"},
            "data": {"values": [{"category": "A", "Share": 60}]},
            "encoding": {
                "theta": {"field": "Share", "type": "quantitative"},
                "color": {"field": "category", "type": "nominal"},
            },
            "x-slide-title": "Share",
        })])
        result = generate_dash(deck)
        assert "px.pie" in result

    def test_scatter_chart(self):
        deck = Deck(name="test", charts=[SlideChart(spec={
            "mark": "point",
            "data": {"values": [{"x": 1, "y": 2}]},
            "encoding": {
                "x": {"field": "x", "type": "quantitative"},
                "y": {"field": "y", "type": "quantitative"},
            },
            "x-slide-title": "Scatter",
        })])
        result = generate_dash(deck)
        assert "px.scatter" in result


class TestGenerateDashEscape:
    def test_newline_in_title_produces_valid_python(self):
        deck = Deck(name="test", charts=[SlideChart(spec={
            "mark": "bar",
            "data": {"values": [{"category": "A", "val": 1}]},
            "encoding": {
                "x": {"field": "category", "type": "nominal"},
                "y": {"field": "val", "type": "quantitative"},
            },
            "x-slide-title": "Line One\nLine Two",
        })])
        result = generate_dash(deck)
        compile(result, "<newline_title>", "exec")
        assert "Line One Line Two" in result

    def test_quote_in_title_produces_valid_python(self):
        deck = Deck(name="test", charts=[SlideChart(spec={
            "mark": "bar",
            "data": {"values": [{"category": "A", "val": 1}]},
            "encoding": {
                "x": {"field": "category", "type": "nominal"},
                "y": {"field": "val", "type": "quantitative"},
            },
            "x-slide-title": 'Revenue "Q1"',
        })])
        result = generate_dash(deck)
        compile(result, "<quote_title>", "exec")


class TestGenerateDashEmpty:
    def test_empty_deck(self):
        deck = Deck(name="empty")
        result = generate_dash(deck)
        compile(result, "<empty>", "exec")
        assert "app.layout" in result
