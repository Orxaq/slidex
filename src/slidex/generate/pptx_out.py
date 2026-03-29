"""Generate PowerPoint files from a Deck."""

from __future__ import annotations

import json
import logging
from io import BytesIO
from pathlib import Path
from typing import Any

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.util import Inches, Pt

from slidex.chart_mapping import vegalite_to_ooxml
from slidex.ir import Deck, SlideChart

logger = logging.getLogger(__name__)


def generate_pptx(deck: Deck, output: str | Path) -> None:
    prs = Presentation()
    for chart in deck.charts:
        _add_slide(prs, chart)
    prs.save(str(output))


def _add_slide(prs: Presentation, chart: SlideChart) -> None:
    slide_layout = prs.slide_layouts[5]  # Blank layout
    slide = prs.slides.add_slide(slide_layout)

    title = chart.title
    if title:
        txbox = slide.shapes.add_textbox(
            Inches(0.5), Inches(0.2), Inches(9), Inches(0.6)
        )
        tf = txbox.text_frame
        tf.text = title
        for paragraph in tf.paragraphs:
            paragraph.font.size = Pt(24)
            paragraph.font.bold = True

    mark = chart.mark
    ooxml_type = vegalite_to_ooxml(mark)

    if ooxml_type is not None:
        _add_native_chart(slide, chart, ooxml_type)
    else:
        _add_fallback(slide, chart)


def _add_native_chart(slide: Any, chart: SlideChart, ooxml_type: int) -> None:
    from pptx.chart.data import XyChartData
    
    encoding = chart.spec.get("encoding", {})
    data_values = chart.data_values

    if not data_values:
        return

    # XY scatter plots use XyChartData instead of CategoryChartData
    if chart.mark == "point":
        chart_data = XyChartData()
        
        # Group by series if present
        if "series" in data_values[0]:
            series_data = {}
            for d in data_values:
                series_name = d.get("series", "Series 1")
                if series_name not in series_data:
                    series_data[series_name] = []
                series_data[series_name].append((d.get("x", 0), d.get("y", 0)))
            
            for series_name, points in series_data.items():
                series = chart_data.add_series(series_name)
                for x, y in points:
                    series.add_data_point(x, y)
        else:
            # Single series
            series = chart_data.add_series(chart.title or "Data")
            for d in data_values:
                series.add_data_point(d.get("x", 0), d.get("y", 0))
        
        slide.shapes.add_chart(
            ooxml_type,
            Inches(1), Inches(1.2), Inches(8), Inches(5.3),
            chart_data,
        )
        return

    chart_data = CategoryChartData()

    if chart.mark == "arc":
        color_field = encoding.get("color", {}).get("field", "category")
        theta_field = encoding.get("theta", {}).get("field", "value")
        categories = [str(d.get(color_field, "")) for d in data_values]
        values = [d.get(theta_field, 0) for d in data_values]
        chart_data.categories = categories
        chart_data.add_series("Values", values)
    elif "series" in data_values[0]:
        x_enc = encoding.get("x", {})
        y_enc = encoding.get("y", {})
        if x_enc.get("type") == "nominal":
            cat_field = x_enc.get("field", "category")
            val_field = y_enc.get("field", "value")
        else:
            cat_field = y_enc.get("field", "category")
            val_field = x_enc.get("field", "value")

        categories_seen: list[str] = []
        for d in data_values:
            cat = str(d.get(cat_field, ""))
            if cat not in categories_seen:
                categories_seen.append(cat)
        chart_data.categories = categories_seen

        series_names: list[str] = []
        for d in data_values:
            s = d.get("series", "")
            if s not in series_names:
                series_names.append(s)

        for sname in series_names:
            vals = [
                d.get(val_field, 0)
                for d in data_values
                if d.get("series") == sname
            ]
            chart_data.add_series(sname, vals)
    else:
        x_enc = encoding.get("x", {})
        y_enc = encoding.get("y", {})

        # Determine which axis is the category (nominal) and which is the value
        if x_enc.get("type") == "nominal":
            cat_field = x_enc.get("field", "category")
            val_field = y_enc.get("field", "value")
        else:
            cat_field = y_enc.get("field", "category")
            val_field = x_enc.get("field", "value")

        # Try to find the value field in the data
        sample = data_values[0]
        if val_field not in sample:
            # Fallback: use the first field that isn't the category field
            value_fields = [k for k in sample if k != cat_field]
            val_field = value_fields[0] if value_fields else "value"

        categories = [str(d.get(cat_field, "")) for d in data_values]
        values = [d.get(val_field, 0) for d in data_values]
        chart_data.categories = categories
        chart_data.add_series(val_field, values)

    slide.shapes.add_chart(
        ooxml_type,
        Inches(1), Inches(1.2), Inches(8), Inches(5.3),
        chart_data,
    )


def _add_fallback(slide: Any, chart: SlideChart) -> None:
    rendered = _try_render_image(chart)
    if rendered is not None:
        slide.shapes.add_picture(
            rendered,
            Inches(1), Inches(1.2), Inches(8), Inches(5.3),
        )
        return

    txbox = slide.shapes.add_textbox(
        Inches(1), Inches(3), Inches(8), Inches(1.5)
    )
    tf = txbox.text_frame
    tf.text = (
        f"Chart type '{chart.mark}' is not supported for native PowerPoint output. "
        f"Install vl-convert-python for image rendering."
    )
    for paragraph in tf.paragraphs:
        paragraph.font.size = Pt(14)


def _try_render_image(chart: SlideChart) -> BytesIO | None:
    try:
        import vl_convert as vlc
    except ImportError:
        return None

    try:
        pure_spec = chart.pure_vegalite()
        png_data = vlc.vegalite_to_png(json.dumps(pure_spec))
        return BytesIO(png_data)
    except Exception:
        logger.warning("Failed to render chart '%s' to image", chart.title, exc_info=True)
        return None
