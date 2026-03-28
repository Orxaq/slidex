"""Tests for Observable markdown generation."""

from __future__ import annotations

from pathlib import Path

import pytest

from slidex.generate.observable import generate_observable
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
            SlideChart(spec={
                "$schema": "https://vega.github.io/schema/vega-lite/v5.json",
                "mark": "line",
                "data": {"values": [
                    {"category": "Jan", "series": "Rev", "value": 10},
                    {"category": "Feb", "series": "Rev", "value": 20},
                ]},
                "encoding": {
                    "x": {"field": "category", "type": "nominal"},
                    "y": {"field": "value", "type": "quantitative"},
                    "color": {"field": "series", "type": "nominal"},
                },
                "x-slide-title": "Trend Analysis",
            }),
        ],
    )


class TestGenerateObservable:
    def test_returns_string(self, sample_deck: Deck):
        result = generate_observable(sample_deck)
        assert isinstance(result, str)

    def test_has_frontmatter(self, sample_deck: Deck):
        result = generate_observable(sample_deck)
        assert result.startswith("---\n")
        assert "title: quarterly_review" in result

    def test_has_slide_headings(self, sample_deck: Deck):
        result = generate_observable(sample_deck)
        assert "## Revenue Overview" in result
        assert "## Trend Analysis" in result

    def test_has_bullets(self, sample_deck: Deck):
        result = generate_observable(sample_deck)
        assert "- Revenue doubled in Q2" in result

    def test_has_data_block(self, sample_deck: Deck):
        result = generate_observable(sample_deck)
        assert "```js" in result
        assert '"category"' in result

    def test_has_plot_call(self, sample_deck: Deck):
        result = generate_observable(sample_deck)
        assert "Plot." in result

    def test_bar_uses_barY(self, sample_deck: Deck):
        result = generate_observable(sample_deck)
        assert "Plot.barY" in result

    def test_line_uses_lineY(self, sample_deck: Deck):
        result = generate_observable(sample_deck)
        assert "Plot.lineY" in result

    def test_write_to_file(self, sample_deck: Deck, tmp_path: Path):
        out = tmp_path / "notebook.md"
        generate_observable(sample_deck, output=out)
        assert out.exists()
        content = out.read_text()
        assert "## Revenue Overview" in content


class TestGenerateObservableArc:
    def test_arc_renders_as_table(self):
        deck = Deck(
            name="pie_test",
            charts=[SlideChart(spec={
                "$schema": "https://vega.github.io/schema/vega-lite/v5.json",
                "mark": {"type": "arc"},
                "data": {"values": [
                    {"category": "A", "Share": 60},
                    {"category": "B", "Share": 40},
                ]},
                "encoding": {
                    "theta": {"field": "Share", "type": "quantitative"},
                    "color": {"field": "category", "type": "nominal"},
                },
                "x-slide-title": "Market Share",
            })],
        )
        result = generate_observable(deck)
        assert "Inputs.table" in result


class TestGenerateObservableEmpty:
    def test_empty_deck(self):
        deck = Deck(name="empty")
        result = generate_observable(deck)
        assert "title: empty" in result
