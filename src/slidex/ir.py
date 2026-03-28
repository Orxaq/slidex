"""Extended Vega-Lite IR types for slidex.

SlideChart wraps a standard Vega-Lite spec dict with typed accessors
for x-slide-* extension fields. Deck is an ordered collection of
SlideCharts from a single presentation.
"""

from __future__ import annotations

from typing import Any

from pydantic import BaseModel, Field


class SlideChart(BaseModel):
    """A chart with a Vega-Lite spec and slide metadata extensions.

    The spec dict is a standard Vega-Lite JSON object. Slide-specific
    metadata is stored as x-slide-* keys directly in the spec, keeping
    specs renderable by any Vega-Lite compliant tool.
    """

    spec: dict[str, Any]

    @property
    def title(self) -> str:
        return self.spec.get("x-slide-title", "")

    @property
    def bullets(self) -> list[str]:
        return self.spec.get("x-slide-bullets", [])

    @property
    def layout(self) -> dict[str, Any]:
        return self.spec.get("x-slide-layout", {})

    @property
    def source_ref(self) -> str:
        return self.spec.get("x-source-ref", "")

    @property
    def mark(self) -> str:
        m = self.spec.get("mark", "")
        if isinstance(m, dict):
            return m.get("type", "")
        return m

    @property
    def data_values(self) -> list[dict[str, Any]]:
        data = self.spec.get("data", {})
        return data.get("values", [])

    def pure_vegalite(self) -> dict[str, Any]:
        """Return the spec with x-* extension fields stripped."""
        return {k: v for k, v in self.spec.items() if not k.startswith("x-")}


class Deck(BaseModel):
    """An ordered collection of charts from a single presentation."""

    name: str
    charts: list[SlideChart] = Field(default_factory=list)
    source_path: str = ""

    @property
    def titles(self) -> list[str]:
        return [c.title for c in self.charts]
