"""Plugin protocol for analysis engines.

External packages implement AnalysisEngine to provide filter/slice
suggestions for slidex dashboards. Plugins are discovered via the
'slidex.engines' entry point group.
"""

from __future__ import annotations

import logging
from dataclasses import dataclass, field
from importlib.metadata import entry_points
from typing import Any, Protocol, runtime_checkable

logger = logging.getLogger(__name__)


@dataclass(frozen=True)
class FilterSuggestion:
    """A suggested filter operation for a dashboard."""

    dimension: str
    values: list[Any]
    rationale: str
    metadata: dict[str, Any] = field(default_factory=dict)


@runtime_checkable
class AnalysisEngine(Protocol):
    """Protocol for analysis engine plugins."""

    def suggest_filters(
        self,
        specs: list[dict[str, Any]],
        data: list[dict[str, Any]],
    ) -> list[FilterSuggestion]: ...


def discover_engines() -> list[AnalysisEngine]:
    """Discover installed analysis engine plugins via 'slidex.engines' entry points."""
    engines: list[AnalysisEngine] = []
    for ep in entry_points(group="slidex.engines"):
        try:
            factory = ep.load()
            engine = factory()
            if isinstance(engine, AnalysisEngine):
                engines.append(engine)
            else:
                logger.warning("Entry point '%s' did not produce an AnalysisEngine", ep.name)
        except Exception:
            logger.warning("Failed to load engine '%s'", ep.name, exc_info=True)
    return engines
