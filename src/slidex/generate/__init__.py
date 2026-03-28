# src/slidex/generate/__init__.py
"""Output generators for slidex decks."""

from __future__ import annotations

from pathlib import Path
from typing import TYPE_CHECKING

if TYPE_CHECKING:
    from slidex.ir import Deck


def generate(
    deck: Deck,
    format: str,
    output: str | Path | None = None,
) -> str:
    """Generate output from a Deck in the specified format."""
    if format == "observable":
        from slidex.generate.observable import generate_observable
        return generate_observable(deck, output=output)
    elif format == "dash":
        from slidex.generate.dash_app import generate_dash
        return generate_dash(deck, output=output)
    elif format == "pptx":
        from slidex.generate.pptx_out import generate_pptx
        if output is None:
            raise ValueError("Output path required for pptx format")
        generate_pptx(deck, output=output)
        return str(output)
    else:
        raise ValueError(
            f"Unsupported format: {format!r}. Use 'observable', 'dash', or 'pptx'."
        )
