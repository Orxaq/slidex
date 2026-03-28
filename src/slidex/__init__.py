"""Slidex - PowerPoint to interactive dashboard roundtrip via Vega-Lite."""

__version__ = "0.1.0"

from slidex.ir import Deck, SlideChart
from slidex.ingest import ingest
from slidex.generate import generate
from slidex.plugins import AnalysisEngine, FilterSuggestion, discover_engines

__all__ = [
    "__version__",
    "Deck",
    "SlideChart",
    "ingest",
    "generate",
    "AnalysisEngine",
    "FilterSuggestion",
    "discover_engines",
]
