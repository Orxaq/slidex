# src/slidex/ingest.py
"""PowerPoint ingestion — extract slides and charts into extended Vega-Lite IR.

Parses .pptx files using python-pptx, extracting slide structure (titles,
text) and chart data (categories, series, chart types). Each chart becomes
a Vega-Lite spec with x-slide-* metadata extensions.
"""

from __future__ import annotations

from pathlib import Path
from typing import Any

from pptx import Presentation
from pptx.shapes.base import BaseShape
from pptx.slide import Slide

from slidex.chart_mapping import ChartInfo, ooxml_to_vegalite
from slidex.ir import Deck, SlideChart

VEGALITE_SCHEMA = "https://vega.github.io/schema/vega-lite/v5.json"


def ingest(path: str | Path) -> Deck:
    """Ingest a PowerPoint file and return a Deck of extended Vega-Lite specs."""
    path = Path(path)
    if not path.exists():
        raise FileNotFoundError(f"File not found: {path}")

    prs = Presentation(str(path))
    charts: list[SlideChart] = []

    for slide_idx, slide in enumerate(prs.slides, start=1):
        title = _extract_title(slide)
        chart_num = 0
        for shape in slide.shapes:
            if shape.has_chart:
                chart_num += 1
                spec = _chart_to_vegalite(shape, title, slide_idx, chart_num)
                if spec is not None:
                    charts.append(SlideChart(spec=spec))

    return Deck(name=path.stem, charts=charts, source_path=str(path))


def _extract_title(slide: Slide) -> str:
    if slide.shapes.title is not None:
        return slide.shapes.title.text
    return ""


def _chart_to_vegalite(
    shape: BaseShape, slide_title: str, slide_idx: int, chart_num: int,
) -> dict[str, Any] | None:
    chart = shape.chart
    chart_info = ooxml_to_vegalite(chart.chart_type)
    if chart_info is None:
        return None

    plot = chart.plots[0]
    categories = [str(c) for c in plot.categories]
    series_list = list(plot.series)

    data_values = _extract_data(categories, series_list, chart_info)
    encoding = _build_encoding(series_list, chart_info)

    spec: dict[str, Any] = {
        "$schema": VEGALITE_SCHEMA,
        "data": {"values": data_values},
        "encoding": encoding,
        "x-slide-title": slide_title,
        "x-source-ref": f"slide:{slide_idx}/chart:{chart_num}",
    }

    if chart_info.mark == "arc":
        spec["mark"] = {"type": "arc"}
    else:
        spec["mark"] = chart_info.mark

    return spec


def _extract_data(
    categories: list[str], series_list: list, chart_info: ChartInfo,
) -> list[dict[str, Any]]:
    data: list[dict[str, Any]] = []

    if len(series_list) == 1:
        series = series_list[0]
        name = series.name or "value"
        for cat, val in zip(categories, series.values):
            data.append({"category": cat, name: val})
    else:
        for series in series_list:
            name = series.name or "value"
            for cat, val in zip(categories, series.values):
                data.append({"category": cat, "series": name, "value": val})

    return data


def _build_encoding(series_list: list, chart_info: ChartInfo) -> dict[str, Any]:
    if chart_info.mark == "arc":
        encoding: dict[str, Any] = {
            "theta": {"field": "value", "type": "quantitative"},
            "color": {"field": "category", "type": "nominal"},
        }
        if len(series_list) == 1:
            name = series_list[0].name or "value"
            encoding["theta"]["field"] = name
        return encoding

    if chart_info.mark == "point":
        y_name = series_list[0].name if series_list else "value"
        return {
            "x": {"field": "category", "type": "nominal"},
            "y": {"field": y_name or "value", "type": "quantitative"},
        }

    if len(series_list) == 1:
        name = series_list[0].name or "value"
        x_field = "category"
        y_field = name
    else:
        x_field = "category"
        y_field = "value"

    encoding = {
        "x": {"field": x_field, "type": "nominal"},
        "y": {"field": y_field, "type": "quantitative"},
    }

    if len(series_list) > 1:
        encoding["color"] = {"field": "series", "type": "nominal"}

    if chart_info.stacked:
        encoding["y"]["stack"] = True

    if chart_info.horizontal:
        encoding["x"], encoding["y"] = encoding["y"], encoding["x"]

    return encoding
