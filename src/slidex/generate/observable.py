# src/slidex/generate/observable.py
"""Generate Observable Framework markdown from a Deck."""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any

from slidex.ir import Deck, SlideChart

_MARK_TO_PLOT: dict[str, str] = {
    "bar": "Plot.barY",
    "line": "Plot.lineY",
    "point": "Plot.dot",
    "area": "Plot.areaY",
}


def generate_observable(
    deck: Deck,
    output: str | Path | None = None,
) -> str:
    sections: list[str] = []
    sections.append(f"---\ntitle: {deck.name}\n---\n")

    if not deck.charts:
        content = "\n".join(sections)
        if output is not None:
            Path(output).write_text(content)
        return content

    for i, chart in enumerate(deck.charts):
        sections.append(_render_chart_section(chart, i + 1))

    content = "\n".join(sections)
    if output is not None:
        Path(output).write_text(content)
    return content


def _render_chart_section(chart: SlideChart, index: int) -> str:
    parts: list[str] = []

    title = chart.title or f"Chart {index}"
    parts.append(f"## {title}\n")

    for bullet in chart.bullets:
        parts.append(f"- {bullet}")
    if chart.bullets:
        parts.append("")

    var_name = f"data_s{index}"
    data_json = json.dumps(chart.data_values, indent=2)
    parts.append(f"```js\nconst {var_name} = {data_json};\n```\n")

    plot_code = _build_plot_code(chart, var_name)
    parts.append(f"```js\n{plot_code}\n```\n")

    return "\n".join(parts)


def _build_plot_code(chart: SlideChart, var_name: str) -> str:
    mark = chart.mark
    encoding = chart.spec.get("encoding", {})

    if mark == "arc":
        # Observable Plot has no built-in arc/pie mark; render as a data table
        return f"Inputs.table({var_name})"

    plot_fn = _MARK_TO_PLOT.get(mark, "Plot.dot")

    x_field = encoding.get("x", {}).get("field", "category")
    y_field = encoding.get("y", {}).get("field", "value")

    opts = f'{{x: "{x_field}", y: "{y_field}"}}'

    if "color" in encoding:
        color_field = encoding["color"].get("field", "series")
        opts = f'{{x: "{x_field}", y: "{y_field}", stroke: "{color_field}"}}'
        if mark == "bar":
            opts = f'{{x: "{x_field}", y: "{y_field}", fill: "{color_field}"}}'

    return f"""Plot.plot({{
  marks: [
    {plot_fn}({var_name}, {opts})
  ]
}})"""
