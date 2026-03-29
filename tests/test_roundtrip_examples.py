"""Tests for the 7 roundtrip examples.

These tests verify that:
1. Each example can be generated
2. Roundtrip conversion preserves data
3. Chart types are maintained
4. Data values are correct
"""

import json
from pathlib import Path

import pytest

from slidex import ingest, generate


# Fixtures for temporary directories
@pytest.fixture
def examples_dir(tmp_path):
    """Create a temporary examples directory."""
    examples = tmp_path / "examples"
    examples.mkdir()
    return examples


@pytest.fixture
def output_dir(tmp_path):
    """Create a temporary output directory."""
    output = tmp_path / "output"
    output.mkdir()
    return output


# Helper functions
def create_simple_bar(output_path: Path) -> Path:
    """Create Example 1: Simple Bar Chart."""
    from pptx import Presentation
    from pptx.chart.data import CategoryChartData
    from pptx.enum.chart import XL_CHART_TYPE
    from pptx.util import Inches, Pt

    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[5])
    
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.2), Inches(9), Inches(0.6))
    title_box.text_frame.text = "Q1 Sales Performance"
    title_box.text_frame.paragraphs[0].font.size = Pt(24)
    title_box.text_frame.paragraphs[0].font.bold = True
    
    chart_data = CategoryChartData()
    chart_data.categories = ["Jan", "Feb", "Mar"]
    chart_data.add_series("Revenue", (23.5, 30.2, 28.7))
    
    slide.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED,
        Inches(1), Inches(1.2), Inches(8), Inches(5.3),
        chart_data
    )
    
    prs.save(str(output_path))
    return output_path


def create_multi_series_bar(output_path: Path) -> Path:
    """Create Example 2: Multi-Series Bar Chart."""
    from pptx import Presentation
    from pptx.chart.data import CategoryChartData
    from pptx.enum.chart import XL_CHART_TYPE
    from pptx.util import Inches, Pt

    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[5])
    
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.2), Inches(9), Inches(0.6))
    title_box.text_frame.text = "Sales vs Target Comparison"
    title_box.text_frame.paragraphs[0].font.size = Pt(24)
    
    chart_data = CategoryChartData()
    chart_data.categories = ["Q1", "Q2", "Q3", "Q4"]
    chart_data.add_series("Actual", (120, 145, 167, 189))
    chart_data.add_series("Target", (130, 150, 170, 185))
    
    slide.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED,
        Inches(1), Inches(1.2), Inches(8), Inches(5.3),
        chart_data
    )
    
    prs.save(str(output_path))
    return output_path


def create_horizontal_bar(output_path: Path) -> Path:
    """Create Example 3: Horizontal Bar Chart."""
    from pptx import Presentation
    from pptx.chart.data import CategoryChartData
    from pptx.enum.chart import XL_CHART_TYPE
    from pptx.util import Inches, Pt

    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[5])
    
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.2), Inches(9), Inches(0.6))
    title_box.text_frame.text = "Market Share by Region"
    title_box.text_frame.paragraphs[0].font.size = Pt(24)
    
    chart_data = CategoryChartData()
    chart_data.categories = ["North America", "Europe", "Asia Pacific", "Latin America", "MEA"]
    chart_data.add_series("Market Share %", (35.2, 28.4, 22.1, 9.5, 4.8))
    
    slide.shapes.add_chart(
        XL_CHART_TYPE.BAR_CLUSTERED,
        Inches(1), Inches(1.2), Inches(8), Inches(5.3),
        chart_data
    )
    
    prs.save(str(output_path))
    return output_path


def create_line_chart(output_path: Path) -> Path:
    """Create Example 4: Line Chart."""
    from pptx import Presentation
    from pptx.chart.data import CategoryChartData
    from pptx.enum.chart import XL_CHART_TYPE
    from pptx.util import Inches, Pt

    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[5])
    
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.2), Inches(9), Inches(0.6))
    title_box.text_frame.text = "Website Traffic Growth"
    title_box.text_frame.paragraphs[0].font.size = Pt(24)
    
    chart_data = CategoryChartData()
    chart_data.categories = ["Jan", "Feb", "Mar", "Apr", "May", "Jun"]
    chart_data.add_series("Visitors (thousands)", (45, 52, 48, 67, 73, 89))
    
    slide.shapes.add_chart(
        XL_CHART_TYPE.LINE_MARKERS,
        Inches(1), Inches(1.2), Inches(8), Inches(5.3),
        chart_data
    )
    
    prs.save(str(output_path))
    return output_path


def create_pie_chart(output_path: Path) -> Path:
    """Create Example 5: Pie Chart."""
    from pptx import Presentation
    from pptx.chart.data import CategoryChartData
    from pptx.enum.chart import XL_CHART_TYPE
    from pptx.util import Inches, Pt

    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[5])
    
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.2), Inches(9), Inches(0.6))
    title_box.text_frame.text = "Revenue by Product Category"
    title_box.text_frame.paragraphs[0].font.size = Pt(24)
    
    chart_data = CategoryChartData()
    chart_data.categories = ["Software", "Hardware", "Services", "Consulting", "Other"]
    chart_data.add_series("Revenue", (42.5, 28.3, 15.7, 10.2, 3.3))
    
    slide.shapes.add_chart(
        XL_CHART_TYPE.PIE,
        Inches(1), Inches(1.2), Inches(8), Inches(5.3),
        chart_data
    )
    
    prs.save(str(output_path))
    return output_path


def create_stacked_area(output_path: Path) -> Path:
    """Create Example 6: Stacked Area Chart."""
    from pptx import Presentation
    from pptx.chart.data import CategoryChartData
    from pptx.enum.chart import XL_CHART_TYPE
    from pptx.util import Inches, Pt

    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[5])
    
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.2), Inches(9), Inches(0.6))
    title_box.text_frame.text = "Resource Allocation Over Time"
    title_box.text_frame.paragraphs[0].font.size = Pt(24)
    
    chart_data = CategoryChartData()
    chart_data.categories = ["Q1", "Q2", "Q3", "Q4"]
    chart_data.add_series("Engineering", (40, 42, 45, 48))
    chart_data.add_series("Marketing", (25, 28, 30, 32))
    chart_data.add_series("Sales", (20, 22, 25, 28))
    chart_data.add_series("Operations", (15, 15, 16, 17))
    
    slide.shapes.add_chart(
        XL_CHART_TYPE.AREA_STACKED,
        Inches(1), Inches(1.2), Inches(8), Inches(5.3),
        chart_data
    )
    
    prs.save(str(output_path))
    return output_path


def create_multi_series_line(output_path: Path) -> Path:
    """Create Example 7: Multi-Series Line Chart."""
    from pptx import Presentation
    from pptx.chart.data import CategoryChartData
    from pptx.enum.chart import XL_CHART_TYPE
    from pptx.util import Inches, Pt

    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[5])
    
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.2), Inches(9), Inches(0.6))
    title_box.text_frame.text = "Product Performance Comparison"
    title_box.text_frame.paragraphs[0].font.size = Pt(24)
    
    chart_data = CategoryChartData()
    chart_data.categories = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug"]
    chart_data.add_series("Product A", (120, 135, 142, 155, 168, 175, 188, 195))
    chart_data.add_series("Product B", (95, 102, 115, 125, 138, 145, 152, 160))
    chart_data.add_series("Product C", (75, 82, 88, 95, 102, 110, 118, 125))
    
    slide.shapes.add_chart(
        XL_CHART_TYPE.LINE_MARKERS,
        Inches(1), Inches(1.2), Inches(8), Inches(5.3),
        chart_data
    )
    
    prs.save(str(output_path))
    return output_path


def verify_roundtrip(original_path: Path, expected_mark: str, expected_data_count: int):
    """Verify a complete roundtrip conversion."""
    # Step 1: Ingest original
    deck1 = ingest(original_path)
    assert len(deck1.charts) == 1, "Should have exactly 1 chart"
    
    chart1 = deck1.charts[0]
    assert chart1.mark == expected_mark, f"Expected mark {expected_mark}, got {chart1.mark}"
    assert len(chart1.data_values) == expected_data_count, \
        f"Expected {expected_data_count} data points, got {len(chart1.data_values)}"
    
    # Step 2: Generate roundtrip PowerPoint
    roundtrip_path = original_path.parent / f"{original_path.stem}_roundtrip.pptx"
    generate(deck1, "pptx", str(roundtrip_path))
    assert roundtrip_path.exists(), "Roundtrip file should be created"
    
    # Step 3: Ingest roundtrip
    deck2 = ingest(roundtrip_path)
    assert len(deck2.charts) == 1, "Roundtrip should have exactly 1 chart"
    
    chart2 = deck2.charts[0]
    
    # Step 4: Verify preservation
    assert chart2.mark == chart1.mark, "Chart type should be preserved"
    assert len(chart2.data_values) == len(chart1.data_values), \
        "Data point count should be preserved"
    
    return deck1, deck2


# Tests for each example
class TestExample1SimpleBar:
    """Tests for Example 1: Simple Bar Chart."""
    
    def test_creates_chart(self, examples_dir):
        """Test that the chart is created."""
        pptx_path = examples_dir / "example_1.pptx"
        create_simple_bar(pptx_path)
        assert pptx_path.exists()
    
    def test_ingests_correctly(self, examples_dir):
        """Test that ingestion extracts the correct data."""
        pptx_path = examples_dir / "example_1.pptx"
        create_simple_bar(pptx_path)
        
        deck = ingest(pptx_path)
        assert len(deck.charts) == 1
        
        chart = deck.charts[0]
        assert chart.mark == "bar"
        assert len(chart.data_values) == 3
    
    def test_roundtrip(self, examples_dir):
        """Test complete roundtrip conversion."""
        pptx_path = examples_dir / "example_1.pptx"
        create_simple_bar(pptx_path)
        
        deck1, deck2 = verify_roundtrip(pptx_path, "bar", 3)
        
        # Verify specific data values
        chart1 = deck1.charts[0]
        assert chart1.data_values[0]["category"] == "Jan"
        assert chart1.data_values[0]["Revenue"] == 23.5


class TestExample2MultiSeriesBar:
    """Tests for Example 2: Multi-Series Bar Chart."""
    
    def test_creates_chart(self, examples_dir):
        """Test that the chart is created."""
        pptx_path = examples_dir / "example_2.pptx"
        create_multi_series_bar(pptx_path)
        assert pptx_path.exists()
    
    def test_multi_series_structure(self, examples_dir):
        """Test that multi-series data is structured correctly."""
        pptx_path = examples_dir / "example_2.pptx"
        create_multi_series_bar(pptx_path)
        
        deck = ingest(pptx_path)
        chart = deck.charts[0]
        
        # Should have 8 data points (4 categories × 2 series)
        assert len(chart.data_values) == 8
        
        # Should have series field
        assert "series" in chart.data_values[0]
        
        # Should have color encoding
        encoding = chart.spec.get("encoding", {})
        assert "color" in encoding
        assert encoding["color"]["field"] == "series"
    
    def test_roundtrip(self, examples_dir):
        """Test complete roundtrip conversion."""
        pptx_path = examples_dir / "example_2.pptx"
        create_multi_series_bar(pptx_path)
        
        verify_roundtrip(pptx_path, "bar", 8)


class TestExample3HorizontalBar:
    """Tests for Example 3: Horizontal Bar Chart."""
    
    def test_creates_chart(self, examples_dir):
        """Test that the chart is created."""
        pptx_path = examples_dir / "example_3.pptx"
        create_horizontal_bar(pptx_path)
        assert pptx_path.exists()
    
    def test_horizontal_orientation(self, examples_dir):
        """Test that horizontal orientation is detected."""
        pptx_path = examples_dir / "example_3.pptx"
        create_horizontal_bar(pptx_path)
        
        deck = ingest(pptx_path)
        chart = deck.charts[0]
        
        encoding = chart.spec.get("encoding", {})
        
        # In horizontal bar, x should be quantitative, y should be nominal
        assert encoding["x"]["type"] == "quantitative"
        assert encoding["y"]["type"] == "nominal"
    
    def test_roundtrip(self, examples_dir):
        """Test complete roundtrip conversion."""
        pptx_path = examples_dir / "example_3.pptx"
        create_horizontal_bar(pptx_path)
        
        verify_roundtrip(pptx_path, "bar", 5)


class TestExample4LineChart:
    """Tests for Example 4: Line Chart."""
    
    def test_creates_chart(self, examples_dir):
        """Test that the chart is created."""
        pptx_path = examples_dir / "example_4.pptx"
        create_line_chart(pptx_path)
        assert pptx_path.exists()
    
    def test_line_mark(self, examples_dir):
        """Test that mark type is line."""
        pptx_path = examples_dir / "example_4.pptx"
        create_line_chart(pptx_path)
        
        deck = ingest(pptx_path)
        chart = deck.charts[0]
        
        assert chart.mark == "line"
    
    def test_roundtrip(self, examples_dir):
        """Test complete roundtrip conversion."""
        pptx_path = examples_dir / "example_4.pptx"
        create_line_chart(pptx_path)
        
        verify_roundtrip(pptx_path, "line", 6)


class TestExample5PieChart:
    """Tests for Example 5: Pie Chart."""
    
    def test_creates_chart(self, examples_dir):
        """Test that the chart is created."""
        pptx_path = examples_dir / "example_5.pptx"
        create_pie_chart(pptx_path)
        assert pptx_path.exists()
    
    def test_arc_mark(self, examples_dir):
        """Test that mark type is arc."""
        pptx_path = examples_dir / "example_5.pptx"
        create_pie_chart(pptx_path)
        
        deck = ingest(pptx_path)
        chart = deck.charts[0]
        
        assert chart.mark == "arc"
    
    def test_theta_encoding(self, examples_dir):
        """Test that theta encoding is used."""
        pptx_path = examples_dir / "example_5.pptx"
        create_pie_chart(pptx_path)
        
        deck = ingest(pptx_path)
        chart = deck.charts[0]
        
        encoding = chart.spec.get("encoding", {})
        
        # Pie charts use theta and color
        assert "theta" in encoding
        assert "color" in encoding
        assert encoding["theta"]["type"] == "quantitative"
        assert encoding["color"]["type"] == "nominal"
    
    def test_roundtrip(self, examples_dir):
        """Test complete roundtrip conversion."""
        pptx_path = examples_dir / "example_5.pptx"
        create_pie_chart(pptx_path)
        
        verify_roundtrip(pptx_path, "arc", 5)


class TestExample6StackedArea:
    """Tests for Example 6: Stacked Area Chart."""
    
    def test_creates_chart(self, examples_dir):
        """Test that the chart is created."""
        pptx_path = examples_dir / "example_6.pptx"
        create_stacked_area(pptx_path)
        assert pptx_path.exists()
    
    def test_area_mark(self, examples_dir):
        """Test that mark type is area."""
        pptx_path = examples_dir / "example_6.pptx"
        create_stacked_area(pptx_path)
        
        deck = ingest(pptx_path)
        chart = deck.charts[0]
        
        assert chart.mark == "area"
    
    def test_stacking_attribute(self, examples_dir):
        """Test that stacking is enabled."""
        pptx_path = examples_dir / "example_6.pptx"
        create_stacked_area(pptx_path)
        
        deck = ingest(pptx_path)
        chart = deck.charts[0]
        
        encoding = chart.spec.get("encoding", {})
        
        # Should have stack attribute
        assert encoding["y"]["stack"] is True
    
    def test_multi_series(self, examples_dir):
        """Test that 4 series are present."""
        pptx_path = examples_dir / "example_6.pptx"
        create_stacked_area(pptx_path)
        
        deck = ingest(pptx_path)
        chart = deck.charts[0]
        
        # 4 categories × 4 series = 16 data points
        assert len(chart.data_values) == 16
        
        # Check that we have 4 unique series
        series_names = {d["series"] for d in chart.data_values}
        assert len(series_names) == 4
    
    def test_roundtrip(self, examples_dir):
        """Test complete roundtrip conversion."""
        pptx_path = examples_dir / "example_6.pptx"
        create_stacked_area(pptx_path)
        
        verify_roundtrip(pptx_path, "area", 16)


class TestExample7MultiSeriesLine:
    """Tests for Example 7: Multi-Series Line Chart."""
    
    def test_creates_chart(self, examples_dir):
        """Test that the chart is created."""
        pptx_path = examples_dir / "example_7.pptx"
        create_multi_series_line(pptx_path)
        assert pptx_path.exists()
    
    def test_line_mark(self, examples_dir):
        """Test that mark type is line."""
        pptx_path = examples_dir / "example_7.pptx"
        create_multi_series_line(pptx_path)
        
        deck = ingest(pptx_path)
        chart = deck.charts[0]
        
        assert chart.mark == "line"
    
    def test_large_dataset(self, examples_dir):
        """Test that all 24 data points are present."""
        pptx_path = examples_dir / "example_7.pptx"
        create_multi_series_line(pptx_path)
        
        deck = ingest(pptx_path)
        chart = deck.charts[0]
        
        # 8 categories × 3 series = 24 data points
        assert len(chart.data_values) == 24
        
        # Check that we have 3 unique series
        series_names = {d["series"] for d in chart.data_values}
        assert len(series_names) == 3
        assert "Product A" in series_names
        assert "Product B" in series_names
        assert "Product C" in series_names
    
    def test_roundtrip(self, examples_dir):
        """Test complete roundtrip conversion."""
        pptx_path = examples_dir / "example_7.pptx"
        create_multi_series_line(pptx_path)
        
        verify_roundtrip(pptx_path, "line", 24)


class TestMultiFormatGeneration:
    """Tests for multi-format output generation."""
    
    def test_generate_all_formats(self, examples_dir, output_dir):
        """Test generating all output formats from one example."""
        # Create example
        pptx_path = examples_dir / "example_5.pptx"
        create_pie_chart(pptx_path)
        
        # Ingest
        deck = ingest(pptx_path)
        
        # Generate JSON
        json_path = output_dir / "spec.json"
        with open(json_path, "w") as f:
            json.dump(deck.charts[0].spec, f, indent=2)
        assert json_path.exists()
        
        # Verify JSON is valid
        with open(json_path) as f:
            spec = json.load(f)
        assert spec["mark"]["type"] == "arc"
        assert "$schema" in spec
        
        # Generate Observable
        observable_path = output_dir / "notebook.omd"
        generate(deck, "observable", str(observable_path))
        assert observable_path.exists()
        
        # Verify Observable content
        content = observable_path.read_text()
        assert "const data_s1" in content
        assert "Inputs.table" in content
        
        # Generate Dash
        dash_path = output_dir / "app.py"
        generate(deck, "dash", str(dash_path))
        assert dash_path.exists()
        
        # Verify Dash content
        content = dash_path.read_text()
        assert "from dash import" in content
        assert "px.pie" in content
        assert "app.run" in content
        
        # Generate PowerPoint
        pptx_out_path = output_dir / "generated.pptx"
        generate(deck, "pptx", str(pptx_out_path))
        assert pptx_out_path.exists()


class TestVegaLiteSpecification:
    """Tests for Vega-Lite spec structure and validity."""
    
    def test_spec_has_schema(self, examples_dir):
        """Test that specs have the Vega-Lite schema."""
        pptx_path = examples_dir / "example_1.pptx"
        create_simple_bar(pptx_path)
        
        deck = ingest(pptx_path)
        chart = deck.charts[0]
        
        assert "$schema" in chart.spec
        assert "vega-lite" in chart.spec["$schema"]
    
    def test_spec_has_required_fields(self, examples_dir):
        """Test that specs have all required fields."""
        pptx_path = examples_dir / "example_1.pptx"
        create_simple_bar(pptx_path)
        
        deck = ingest(pptx_path)
        chart = deck.charts[0]
        
        assert "data" in chart.spec
        assert "encoding" in chart.spec
        assert "mark" in chart.spec
    
    def test_pure_vegalite_strips_extensions(self, examples_dir):
        """Test that pure_vegalite() removes x-* fields."""
        pptx_path = examples_dir / "example_1.pptx"
        create_simple_bar(pptx_path)
        
        deck = ingest(pptx_path)
        chart = deck.charts[0]
        
        pure_spec = chart.pure_vegalite()
        
        # Should not have x-* fields
        for key in pure_spec:
            assert not key.startswith("x-"), f"Found extension field: {key}"
        
        # Should still have standard fields
        assert "data" in pure_spec
        assert "encoding" in pure_spec
        assert "mark" in pure_spec
    
    def test_extension_fields(self, examples_dir):
        """Test that extension fields are added."""
        pptx_path = examples_dir / "example_1.pptx"
        create_simple_bar(pptx_path)
        
        deck = ingest(pptx_path)
        chart = deck.charts[0]
        
        # Should have source reference
        assert "x-source-ref" in chart.spec
        assert chart.spec["x-source-ref"] == "slide:1/chart:1"


class TestDataStructures:
    """Tests for different data structure patterns."""
    
    def test_single_series_structure(self, examples_dir):
        """Test single-series data structure."""
        pptx_path = examples_dir / "example_1.pptx"
        create_simple_bar(pptx_path)
        
        deck = ingest(pptx_path)
        chart = deck.charts[0]
        
        # Single series: {category, field_name}
        data_point = chart.data_values[0]
        assert "category" in data_point
        assert "Revenue" in data_point
        assert "series" not in data_point
    
    def test_multi_series_structure(self, examples_dir):
        """Test multi-series data structure."""
        pptx_path = examples_dir / "example_2.pptx"
        create_multi_series_bar(pptx_path)
        
        deck = ingest(pptx_path)
        chart = deck.charts[0]
        
        # Multi series: {category, series, value}
        data_point = chart.data_values[0]
        assert "category" in data_point
        assert "series" in data_point
        assert "value" in data_point
    
    def test_pie_structure(self, examples_dir):
        """Test pie chart data structure."""
        pptx_path = examples_dir / "example_5.pptx"
        create_pie_chart(pptx_path)
        
        deck = ingest(pptx_path)
        chart = deck.charts[0]
        
        # Pie: {category, value_field}
        data_point = chart.data_values[0]
        assert "category" in data_point
        assert "Revenue" in data_point


class TestEdgeCases:
    """Tests for edge cases and error handling."""
    
    def test_empty_deck_handling(self, examples_dir):
        """Test handling of PowerPoint with no charts."""
        from pptx import Presentation
        
        prs = Presentation()
        slide = prs.slides.add_slide(prs.slide_layouts[5])
        
        pptx_path = examples_dir / "empty.pptx"
        prs.save(str(pptx_path))
        
        deck = ingest(pptx_path)
        assert len(deck.charts) == 0
    
    def test_deck_metadata(self, examples_dir):
        """Test that deck metadata is preserved."""
        pptx_path = examples_dir / "example_1.pptx"
        create_simple_bar(pptx_path)
        
        deck = ingest(pptx_path)
        
        assert deck.name == "example_1"
        assert deck.source_path == str(pptx_path)
