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
    """Extract slide title from title placeholder or first textbox."""
    if slide.shapes.title is not None and slide.shapes.title.text.strip():
        return slide.shapes.title.text.strip()
    
    # Fallback: look for textboxes (often used for custom titles)
    for shape in slide.shapes:
        if shape.shape_type == 17:  # TEXT_BOX
            text = shape.text.strip()
            if text:
                return text
    
    return ""


def _chart_to_vegalite(
    shape: BaseShape, slide_title: str, slide_idx: int, chart_num: int,
) -> dict[str, Any] | None:
    chart = shape.chart
    chart_info = ooxml_to_vegalite(chart.chart_type)
    if chart_info is None:
        return None

    plot = chart.plots[0]
    series_list = list(plot.series)
    
    # XY scatter charts don't use categories - they have x/y values in series
    if chart_info.mark == "point":
        categories = []
    else:
        categories = [str(c) for c in plot.categories] if plot.categories else []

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

    # Special handling for XY scatter plots
    if chart_info.mark == "point":
        for series in series_list:
            x_values, y_values = _extract_xy_values(series)
            name = series.name or "value"
            for x, y in zip(x_values, y_values):
                if len(series_list) == 1:
                    data.append({"x": x, "y": y})
                else:
                    data.append({"x": x, "y": y, "series": name})
        return data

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


def _extract_xy_values(series) -> tuple[list[float], list[float]]:
    """Extract X and Y values from an XY scatter series."""
    from lxml import etree
    
    elem = series._element
    ns = {'c': 'http://schemas.openxmlformats.org/drawingml/2006/chart'}
    
    x_values = []
    y_values = []
    
    # Extract X values
    xval = elem.find('.//c:xVal', namespaces=ns)
    if xval is not None:
        numref = xval.find('.//c:numRef', namespaces=ns)
        if numref is not None:
            numcache = numref.find('c:numCache', namespaces=ns)
            if numcache is not None:
                pts = numcache.findall('.//c:pt', namespaces=ns)
                x_values = [float(pt.find('c:v', namespaces=ns).text) for pt in pts]
    
    # Extract Y values
    yval = elem.find('.//c:yVal', namespaces=ns)
    if yval is not None:
        numref = yval.find('.//c:numRef', namespaces=ns)
        if numref is not None:
            numcache = numref.find('c:numCache', namespaces=ns)
            if numcache is not None:
                pts = numcache.findall('.//c:pt', namespaces=ns)
                y_values = [float(pt.find('c:v', namespaces=ns).text) for pt in pts]
    
    return x_values, y_values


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
        # XY scatter plots use quantitative x and y
        encoding: dict[str, Any] = {
            "x": {"field": "x", "type": "quantitative"},
            "y": {"field": "y", "type": "quantitative"},
        }
        if len(series_list) > 1:
            encoding["color"] = {"field": "series", "type": "nominal"}
        return encoding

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
