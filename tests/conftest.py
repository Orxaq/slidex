# tests/conftest.py
"""Shared test fixtures for slidex."""

from __future__ import annotations

from pathlib import Path

import pytest
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Inches, Pt


@pytest.fixture
def single_chart_pptx(tmp_path: Path) -> Path:
    """PPTX with one slide containing a title textbox and a bar chart."""
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[5])  # Title Only
    slide.placeholders[0].text = "Q3 Revenue Overview"

    chart_data = CategoryChartData()
    chart_data.categories = ["Q1", "Q2", "Q3", "Q4"]
    chart_data.add_series("Revenue ($M)", (120, 150, 180, 210))
    slide.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED,
        Inches(1), Inches(1.5), Inches(8), Inches(5),
        chart_data,
    )

    path = tmp_path / "single_chart.pptx"
    prs.save(str(path))
    return path


@pytest.fixture
def multi_chart_pptx(tmp_path: Path) -> Path:
    """PPTX with two slides: bar chart and line chart."""
    prs = Presentation()

    # Slide 1: bar chart
    slide1 = prs.slides.add_slide(prs.slide_layouts[5])  # Title Only
    slide1.placeholders[0].text = "Revenue by Quarter"
    cd1 = CategoryChartData()
    cd1.categories = ["Q1", "Q2", "Q3"]
    cd1.add_series("Revenue", (100, 200, 300))
    slide1.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED,
        Inches(1), Inches(1.5), Inches(8), Inches(5),
        cd1,
    )

    # Slide 2: line chart with two series
    slide2 = prs.slides.add_slide(prs.slide_layouts[5])  # Title Only
    slide2.placeholders[0].text = "Trend Analysis"
    cd2 = CategoryChartData()
    cd2.categories = ["Jan", "Feb", "Mar", "Apr"]
    cd2.add_series("Revenue", (10, 20, 30, 40))
    cd2.add_series("Costs", (8, 15, 22, 35))
    slide2.shapes.add_chart(
        XL_CHART_TYPE.LINE,
        Inches(1), Inches(1.5), Inches(8), Inches(5),
        cd2,
    )

    path = tmp_path / "multi_chart.pptx"
    prs.save(str(path))
    return path


@pytest.fixture
def text_only_pptx(tmp_path: Path) -> Path:
    """PPTX with one slide that has a title but no charts."""
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[5])  # Title Only
    slide.placeholders[0].text = "Executive Summary"
    txbox = slide.shapes.add_textbox(Inches(1), Inches(2), Inches(8), Inches(4))
    tf = txbox.text_frame
    tf.text = "Revenue grew 15%"
    p = tf.add_paragraph()
    p.text = "EMEA led growth"

    path = tmp_path / "text_only.pptx"
    prs.save(str(path))
    return path


@pytest.fixture
def empty_pptx(tmp_path: Path) -> Path:
    """PPTX with no slides."""
    prs = Presentation()
    path = tmp_path / "empty.pptx"
    prs.save(str(path))
    return path


@pytest.fixture
def pie_chart_pptx(tmp_path: Path) -> Path:
    """PPTX with a pie chart."""
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[5])  # Title Only
    slide.placeholders[0].text = "Market Share"
    cd = CategoryChartData()
    cd.categories = ["Product A", "Product B", "Product C"]
    cd.add_series("Share", (45, 35, 20))
    slide.shapes.add_chart(
        XL_CHART_TYPE.PIE,
        Inches(1), Inches(1.5), Inches(8), Inches(5),
        cd,
    )

    path = tmp_path / "pie_chart.pptx"
    prs.save(str(path))
    return path
