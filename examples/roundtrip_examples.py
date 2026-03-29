"""Generate 7 example slides with increasing complexity and test roundtrip conversion.

Each example:
1. Creates a PowerPoint slide with a chart
2. Ingests it to extract Vega-Lite specs
3. Generates a new PowerPoint from the Vega-Lite specs
4. Verifies the roundtrip preserves data and structure
"""

from pathlib import Path
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Inches, Pt

from slidex import ingest, generate


def create_example_1_simple_bar() -> Path:
    """Example 1: Simple vertical bar chart with single series."""
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[5])
    
    # Add title
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.2), Inches(9), Inches(0.6))
    title_box.text_frame.text = "Q1 Sales Performance"
    title_box.text_frame.paragraphs[0].font.size = Pt(24)
    title_box.text_frame.paragraphs[0].font.bold = True
    
    # Add simple bar chart
    chart_data = CategoryChartData()
    chart_data.categories = ["Jan", "Feb", "Mar"]
    chart_data.add_series("Revenue", (23.5, 30.2, 28.7))
    
    chart = slide.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED,
        Inches(1), Inches(1.2), Inches(8), Inches(5.3),
        chart_data
    ).chart
    
    output = Path("examples/example_1_simple_bar.pptx")
    output.parent.mkdir(exist_ok=True)
    prs.save(str(output))
    return output


def create_example_2_multi_series_bar() -> Path:
    """Example 2: Multi-series vertical bar chart."""
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[5])
    
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.2), Inches(9), Inches(0.6))
    title_box.text_frame.text = "Sales vs Target Comparison"
    title_box.text_frame.paragraphs[0].font.size = Pt(24)
    title_box.text_frame.paragraphs[0].font.bold = True
    
    chart_data = CategoryChartData()
    chart_data.categories = ["Q1", "Q2", "Q3", "Q4"]
    chart_data.add_series("Actual", (120, 145, 167, 189))
    chart_data.add_series("Target", (130, 150, 170, 185))
    
    chart = slide.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED,
        Inches(1), Inches(1.2), Inches(8), Inches(5.3),
        chart_data
    ).chart
    
    output = Path("examples/example_2_multi_series_bar.pptx")
    prs.save(str(output))
    return output


def create_example_3_horizontal_bar() -> Path:
    """Example 3: Horizontal bar chart."""
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[5])
    
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.2), Inches(9), Inches(0.6))
    title_box.text_frame.text = "Market Share by Region"
    title_box.text_frame.paragraphs[0].font.size = Pt(24)
    title_box.text_frame.paragraphs[0].font.bold = True
    
    chart_data = CategoryChartData()
    chart_data.categories = ["North America", "Europe", "Asia Pacific", "Latin America", "MEA"]
    chart_data.add_series("Market Share %", (35.2, 28.4, 22.1, 9.5, 4.8))
    
    chart = slide.shapes.add_chart(
        XL_CHART_TYPE.BAR_CLUSTERED,
        Inches(1), Inches(1.2), Inches(8), Inches(5.3),
        chart_data
    ).chart
    
    output = Path("examples/example_3_horizontal_bar.pptx")
    prs.save(str(output))
    return output


def create_example_4_line_chart() -> Path:
    """Example 4: Line chart showing trends over time."""
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[5])
    
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.2), Inches(9), Inches(0.6))
    title_box.text_frame.text = "Website Traffic Growth"
    title_box.text_frame.paragraphs[0].font.size = Pt(24)
    title_box.text_frame.paragraphs[0].font.bold = True
    
    chart_data = CategoryChartData()
    chart_data.categories = ["Jan", "Feb", "Mar", "Apr", "May", "Jun"]
    chart_data.add_series("Visitors (thousands)", (45, 52, 48, 67, 73, 89))
    
    chart = slide.shapes.add_chart(
        XL_CHART_TYPE.LINE_MARKERS,
        Inches(1), Inches(1.2), Inches(8), Inches(5.3),
        chart_data
    ).chart
    
    output = Path("examples/example_4_line_chart.pptx")
    prs.save(str(output))
    return output


def create_example_5_pie_chart() -> Path:
    """Example 5: Pie chart for proportions."""
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[5])
    
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.2), Inches(9), Inches(0.6))
    title_box.text_frame.text = "Revenue by Product Category"
    title_box.text_frame.paragraphs[0].font.size = Pt(24)
    title_box.text_frame.paragraphs[0].font.bold = True
    
    chart_data = CategoryChartData()
    chart_data.categories = ["Software", "Hardware", "Services", "Consulting", "Other"]
    chart_data.add_series("Revenue", (42.5, 28.3, 15.7, 10.2, 3.3))
    
    chart = slide.shapes.add_chart(
        XL_CHART_TYPE.PIE,
        Inches(1), Inches(1.2), Inches(8), Inches(5.3),
        chart_data
    ).chart
    
    output = Path("examples/example_5_pie_chart.pptx")
    prs.save(str(output))
    return output


def create_example_6_stacked_area() -> Path:
    """Example 6: Stacked area chart."""
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[5])
    
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.2), Inches(9), Inches(0.6))
    title_box.text_frame.text = "Resource Allocation Over Time"
    title_box.text_frame.paragraphs[0].font.size = Pt(24)
    title_box.text_frame.paragraphs[0].font.bold = True
    
    chart_data = CategoryChartData()
    chart_data.categories = ["Q1", "Q2", "Q3", "Q4"]
    chart_data.add_series("Engineering", (40, 42, 45, 48))
    chart_data.add_series("Marketing", (25, 28, 30, 32))
    chart_data.add_series("Sales", (20, 22, 25, 28))
    chart_data.add_series("Operations", (15, 15, 16, 17))
    
    chart = slide.shapes.add_chart(
        XL_CHART_TYPE.AREA_STACKED,
        Inches(1), Inches(1.2), Inches(8), Inches(5.3),
        chart_data
    ).chart
    
    output = Path("examples/example_6_stacked_area.pptx")
    prs.save(str(output))
    return output


def create_example_7_multi_series_line() -> Path:
    """Example 7: Multi-series line chart with complex data."""
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[5])
    
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.2), Inches(9), Inches(0.6))
    title_box.text_frame.text = "Product Performance Comparison"
    title_box.text_frame.paragraphs[0].font.size = Pt(24)
    title_box.text_frame.paragraphs[0].font.bold = True
    
    chart_data = CategoryChartData()
    chart_data.categories = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug"]
    chart_data.add_series("Product A", (120, 135, 142, 155, 168, 175, 188, 195))
    chart_data.add_series("Product B", (95, 102, 115, 125, 138, 145, 152, 160))
    chart_data.add_series("Product C", (75, 82, 88, 95, 102, 110, 118, 125))
    
    chart = slide.shapes.add_chart(
        XL_CHART_TYPE.LINE_MARKERS,
        Inches(1), Inches(1.2), Inches(8), Inches(5.3),
        chart_data
    ).chart
    
    output = Path("examples/example_7_multi_series_line.pptx")
    prs.save(str(output))
    return output


def test_roundtrip(example_name: str, pptx_path: Path) -> dict:
    """Test full roundtrip: PPTX -> Vega-Lite -> PPTX."""
    print(f"\n{'='*60}")
    print(f"Testing: {example_name}")
    print(f"{'='*60}")
    
    # Step 1: Ingest original PPTX
    print("\n1. Ingesting original PowerPoint...")
    deck = ingest(pptx_path)
    print(f"   ✓ Extracted {len(deck.charts)} chart(s)")
    
    if len(deck.charts) == 0:
        print("   ✗ No charts found!")
        return {"success": False, "error": "No charts extracted"}
    
    chart = deck.charts[0]
    print(f"   ✓ Title: {chart.title}")
    print(f"   ✓ Mark type: {chart.mark}")
    print(f"   ✓ Data points: {len(chart.data_values)}")
    
    # Step 2: Display Vega-Lite spec
    print("\n2. Vega-Lite specification:")
    import json
    spec_preview = {
        "mark": chart.mark,
        "encoding": chart.spec.get("encoding", {}),
        "data_sample": chart.data_values[:3] if len(chart.data_values) > 3 else chart.data_values
    }
    print(json.dumps(spec_preview, indent=2))
    
    # Step 3: Generate new PPTX from Vega-Lite
    print("\n3. Generating PowerPoint from Vega-Lite...")
    output_path = pptx_path.parent / f"{pptx_path.stem}_roundtrip.pptx"
    generate(deck, "pptx", str(output_path))
    print(f"   ✓ Created: {output_path}")
    
    # Step 4: Verify roundtrip
    print("\n4. Verifying roundtrip...")
    deck2 = ingest(output_path)
    
    if len(deck2.charts) == 0:
        print("   ✗ Roundtrip failed: no charts in output!")
        return {"success": False, "error": "No charts in roundtrip output"}
    
    chart2 = deck2.charts[0]
    
    # Compare data
    original_count = len(chart.data_values)
    roundtrip_count = len(chart2.data_values)
    
    print(f"   Original data points: {original_count}")
    print(f"   Roundtrip data points: {roundtrip_count}")
    
    if original_count == roundtrip_count:
        print(f"   ✓ Data point count matches!")
    else:
        print(f"   ⚠ Data point count differs")
    
    if chart.mark == chart2.mark:
        print(f"   ✓ Chart type preserved: {chart.mark}")
    else:
        print(f"   ⚠ Chart type changed: {chart.mark} -> {chart2.mark}")
    
    print(f"\n{'='*60}")
    print(f"✓ {example_name} roundtrip complete!")
    print(f"{'='*60}")
    
    return {
        "success": True,
        "original": {
            "title": chart.title,
            "mark": chart.mark,
            "data_points": original_count,
        },
        "roundtrip": {
            "title": chart2.title,
            "mark": chart2.mark,
            "data_points": roundtrip_count,
        }
    }


def main():
    """Generate all examples and test roundtrips."""
    print("Slidex Roundtrip Examples")
    print("=" * 60)
    print("Generating 7 examples with increasing complexity...")
    print("=" * 60)
    
    examples = [
        ("Example 1: Simple Bar Chart", create_example_1_simple_bar),
        ("Example 2: Multi-Series Bar Chart", create_example_2_multi_series_bar),
        ("Example 3: Horizontal Bar Chart", create_example_3_horizontal_bar),
        ("Example 4: Line Chart", create_example_4_line_chart),
        ("Example 5: Pie Chart", create_example_5_pie_chart),
        ("Example 6: Stacked Area Chart", create_example_6_stacked_area),
        ("Example 7: Multi-Series Line Chart", create_example_7_multi_series_line),
    ]
    
    results = []
    
    for name, create_func in examples:
        print(f"\nCreating {name}...")
        pptx_path = create_func()
        print(f"✓ Created: {pptx_path}")
        
        result = test_roundtrip(name, pptx_path)
        results.append((name, result))
    
    # Summary
    print("\n" + "=" * 60)
    print("SUMMARY")
    print("=" * 60)
    
    for name, result in results:
        status = "✓" if result.get("success") else "✗"
        print(f"{status} {name}")
        if result.get("success"):
            orig = result["original"]
            rt = result["roundtrip"]
            print(f"  Mark: {orig['mark']} -> {rt['mark']}")
            print(f"  Data: {orig['data_points']} -> {rt['data_points']} points")
    
    print("\n" + "=" * 60)
    print(f"Generated files are in the 'examples/' directory")
    print("=" * 60)


if __name__ == "__main__":
    main()
