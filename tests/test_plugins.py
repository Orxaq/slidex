"""Tests for the plugin protocol and discovery."""

from __future__ import annotations

from dataclasses import dataclass
from typing import Any

import pytest

from slidex.plugins import (
    AnalysisEngine,
    FilterSuggestion,
    discover_engines,
)


class TestFilterSuggestion:
    def test_create(self):
        fs = FilterSuggestion(
            dimension="region",
            values=["EMEA", "APAC"],
            rationale="These regions show the clearest effect",
        )
        assert fs.dimension == "region"
        assert fs.values == ["EMEA", "APAC"]
        assert fs.rationale == "These regions show the clearest effect"
        assert fs.metadata == {}

    def test_create_with_metadata(self):
        fs = FilterSuggestion(
            dimension="region",
            values=["EMEA"],
            rationale="Causal path identified",
            metadata={"causal_path": ["pricing", "churn"]},
        )
        assert fs.metadata["causal_path"] == ["pricing", "churn"]


class TestAnalysisEngineProtocol:
    def test_concrete_implementation(self):
        class MyEngine:
            def suggest_filters(
                self,
                specs: list[dict[str, Any]],
                data: list[dict[str, Any]],
            ) -> list[FilterSuggestion]:
                return [
                    FilterSuggestion(
                        dimension="quarter",
                        values=["Q3"],
                        rationale="Q3 shows anomalous growth",
                    )
                ]

        engine = MyEngine()
        result = engine.suggest_filters(
            specs=[{"mark": "bar"}],
            data=[{"quarter": "Q3", "value": 100}],
        )
        assert len(result) == 1
        assert result[0].dimension == "quarter"

    def test_protocol_check(self):
        class ValidEngine:
            def suggest_filters(
                self, specs: list[dict[str, Any]], data: list[dict[str, Any]]
            ) -> list[FilterSuggestion]:
                return []

        class InvalidEngine:
            pass

        assert isinstance(ValidEngine(), AnalysisEngine)
        assert not isinstance(InvalidEngine(), AnalysisEngine)


class TestDiscoverEngines:
    def test_returns_list(self):
        engines = discover_engines()
        assert isinstance(engines, list)
