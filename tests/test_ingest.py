# tests/test_ingest.py
"""Tests for PPTX ingestion pipeline."""

from pathlib import Path

import pytest

from slidex.ingest import ingest
from slidex.ir import Deck, SlideChart


class TestIngestSingleChart:
    def test_returns_deck(self, single_chart_pptx: Path):
        deck = ingest(single_chart_pptx)
        assert isinstance(deck, Deck)

    def test_deck_name_from_filename(self, single_chart_pptx: Path):
        deck = ingest(single_chart_pptx)
        assert deck.name == "single_chart"

    def test_extracts_one_chart(self, single_chart_pptx: Path):
        deck = ingest(single_chart_pptx)
        assert len(deck.charts) == 1

    def test_chart_title(self, single_chart_pptx: Path):
        deck = ingest(single_chart_pptx)
        assert deck.charts[0].title == "Q3 Revenue Overview"

    def test_chart_mark_is_bar(self, single_chart_pptx: Path):
        deck = ingest(single_chart_pptx)
        assert deck.charts[0].mark == "bar"

    def test_chart_has_data(self, single_chart_pptx: Path):
        deck = ingest(single_chart_pptx)
        data = deck.charts[0].data_values
        assert len(data) == 4
        assert data[0]["category"] == "Q1"
        assert data[0]["Revenue ($M)"] == 120

    def test_source_ref(self, single_chart_pptx: Path):
        deck = ingest(single_chart_pptx)
        assert deck.charts[0].source_ref == "slide:1/chart:1"

    def test_source_path(self, single_chart_pptx: Path):
        deck = ingest(single_chart_pptx)
        assert deck.source_path == str(single_chart_pptx)


class TestIngestMultiChart:
    def test_extracts_two_charts(self, multi_chart_pptx: Path):
        deck = ingest(multi_chart_pptx)
        assert len(deck.charts) == 2

    def test_second_chart_is_line(self, multi_chart_pptx: Path):
        deck = ingest(multi_chart_pptx)
        assert deck.charts[1].mark == "line"

    def test_multi_series_data(self, multi_chart_pptx: Path):
        deck = ingest(multi_chart_pptx)
        line_chart = deck.charts[1]
        data = line_chart.data_values
        # 4 categories x 2 series = 8 data points
        assert len(data) == 8
        series_names = {d["series"] for d in data}
        assert series_names == {"Revenue", "Costs"}

    def test_second_chart_source_ref(self, multi_chart_pptx: Path):
        deck = ingest(multi_chart_pptx)
        assert deck.charts[1].source_ref == "slide:2/chart:1"


class TestIngestTextOnly:
    def test_text_only_slide_yields_no_charts(self, text_only_pptx: Path):
        deck = ingest(text_only_pptx)
        assert len(deck.charts) == 0


class TestIngestEmpty:
    def test_empty_pptx_yields_empty_deck(self, empty_pptx: Path):
        deck = ingest(empty_pptx)
        assert len(deck.charts) == 0
        assert deck.name == "empty"


class TestIngestPieChart:
    def test_pie_chart_mark_is_arc(self, pie_chart_pptx: Path):
        deck = ingest(pie_chart_pptx)
        assert deck.charts[0].mark == "arc"

    def test_pie_chart_encoding(self, pie_chart_pptx: Path):
        deck = ingest(pie_chart_pptx)
        encoding = deck.charts[0].spec.get("encoding", {})
        assert "theta" in encoding
        assert "color" in encoding


class TestIngestFileNotFound:
    def test_raises_on_missing_file(self, tmp_path: Path):
        with pytest.raises(FileNotFoundError):
            ingest(tmp_path / "nonexistent.pptx")


class TestIngestVegaLiteValidity:
    def test_spec_has_schema(self, single_chart_pptx: Path):
        deck = ingest(single_chart_pptx)
        assert "$schema" in deck.charts[0].spec

    def test_spec_has_encoding(self, single_chart_pptx: Path):
        deck = ingest(single_chart_pptx)
        assert "encoding" in deck.charts[0].spec

    def test_spec_has_data(self, single_chart_pptx: Path):
        deck = ingest(single_chart_pptx)
        assert "data" in deck.charts[0].spec
