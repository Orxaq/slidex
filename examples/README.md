# Slidex Roundtrip Examples

This directory contains 7 examples demonstrating the full roundtrip conversion capabilities of Slidex, with increasing complexity.

## Overview

Each example:
1. Creates a PowerPoint slide with a chart
2. Ingests it to extract Vega-Lite specs
3. Generates a new PowerPoint from the Vega-Lite specs
4. Verifies the roundtrip preserves data and structure

## Running the Examples

```bash
python examples/roundtrip_examples.py
```

This will generate all example files in the `examples/` directory.

## Examples

### Example 1: Simple Bar Chart
**Complexity Level:** ⭐

A basic vertical bar chart with a single data series showing Q1 sales performance across 3 months.

- **Chart Type:** Column/Bar (Vertical)
- **Data Points:** 3
- **Series:** 1 (Revenue)
- **Vega-Lite Mark:** `bar`

**What it demonstrates:**
- Basic single-series bar chart
- Simple category → value mapping
- Minimal Vega-Lite encoding

**Files:**
- `example_1_simple_bar.pptx` - Original
- `example_1_simple_bar_roundtrip.pptx` - After roundtrip

---

### Example 2: Multi-Series Bar Chart
**Complexity Level:** ⭐⭐

A grouped vertical bar chart comparing actual vs target sales across 4 quarters.

- **Chart Type:** Column/Bar (Vertical, Clustered)
- **Data Points:** 8 (4 categories × 2 series)
- **Series:** 2 (Actual, Target)
- **Vega-Lite Mark:** `bar`

**What it demonstrates:**
- Multi-series data handling
- Color encoding for series differentiation
- Long-form data structure (category, series, value)

**Files:**
- `example_2_multi_series_bar.pptx` - Original
- `example_2_multi_series_bar_roundtrip.pptx` - After roundtrip

---

### Example 3: Horizontal Bar Chart
**Complexity Level:** ⭐⭐

A horizontal bar chart showing market share distribution across 5 regions.

- **Chart Type:** Bar (Horizontal)
- **Data Points:** 5
- **Series:** 1 (Market Share %)
- **Vega-Lite Mark:** `bar`

**What it demonstrates:**
- Horizontal orientation (swapped x/y axes)
- Categorical data with longer labels
- Encoding axis swap detection

**Files:**
- `example_3_horizontal_bar.pptx` - Original
- `example_3_horizontal_bar_roundtrip.pptx` - After roundtrip

---

### Example 4: Line Chart
**Complexity Level:** ⭐⭐⭐

A line chart with markers showing website traffic growth over 6 months.

- **Chart Type:** Line with Markers
- **Data Points:** 6
- **Series:** 1 (Visitors in thousands)
- **Vega-Lite Mark:** `line`

**What it demonstrates:**
- Time-series data visualization
- Line chart conversion
- Trend analysis representation

**Files:**
- `example_4_line_chart.pptx` - Original
- `example_4_line_chart_roundtrip.pptx` - After roundtrip

---

### Example 5: Pie Chart
**Complexity Level:** ⭐⭐⭐

A pie chart showing revenue distribution across 5 product categories.

- **Chart Type:** Pie
- **Data Points:** 5
- **Series:** 1 (Revenue)
- **Vega-Lite Mark:** `arc`

**What it demonstrates:**
- Proportional/part-to-whole visualization
- Arc mark (theta encoding)
- Color encoding for categories
- Different encoding pattern (theta + color vs x + y)

**Files:**
- `example_5_pie_chart.pptx` - Original
- `example_5_pie_chart_roundtrip.pptx` - After roundtrip

---

### Example 6: Stacked Area Chart
**Complexity Level:** ⭐⭐⭐⭐

A stacked area chart showing resource allocation across 4 departments over 4 quarters.

- **Chart Type:** Area (Stacked)
- **Data Points:** 16 (4 categories × 4 series)
- **Series:** 4 (Engineering, Marketing, Sales, Operations)
- **Vega-Lite Mark:** `area`

**What it demonstrates:**
- Complex multi-series stacking
- Stack encoding attribute
- Cumulative visualization
- Large multi-dimensional dataset

**Files:**
- `example_6_stacked_area.pptx` - Original
- `example_6_stacked_area_roundtrip.pptx` - After roundtrip

---

### Example 7: Multi-Series Line Chart
**Complexity Level:** ⭐⭐⭐⭐⭐

A complex line chart comparing 3 products' performance across 8 months with 24 total data points.

- **Chart Type:** Line with Markers
- **Data Points:** 24 (8 categories × 3 series)
- **Series:** 3 (Product A, Product B, Product C)
- **Vega-Lite Mark:** `line`

**What it demonstrates:**
- Most complex multi-series line chart
- Large dataset with multiple trends
- Color-coded series comparison
- Long time series (8 periods)
- Full Vega-Lite encoding with x, y, and color channels

**Files:**
- `example_7_multi_series_line.pptx` - Original
- `example_7_multi_series_line_roundtrip.pptx` - After roundtrip

---

## Roundtrip Verification

Each example verifies:
- ✓ Chart type preservation (mark type)
- ✓ Data point count matches
- ✓ Data values preserved
- ✓ Encoding structure maintained

All 7 examples successfully complete the full roundtrip with 100% data fidelity.

## Vega-Lite Intermediate Representation

The examples demonstrate Slidex's IR capabilities:

- **Extended Vega-Lite specs** with `x-slide-*` metadata
- **Standard encodings:** x, y, color, theta
- **Mark types:** bar, line, area, arc, point
- **Data structures:** single-series and multi-series
- **Layout hints:** horizontal vs vertical orientation, stacking

## Supported Chart Types

| PowerPoint Chart | Vega-Lite Mark | Example |
|------------------|----------------|---------|
| Column (Clustered) | `bar` | 1, 2 |
| Bar (Horizontal) | `bar` | 3 |
| Line | `line` | 4, 7 |
| Pie | `arc` | 5 |
| Area (Stacked) | `area` | 6 |

## Further Exploration

To view the Vega-Lite specs for any example:

```python
from slidex import ingest
import json

deck = ingest("examples/example_5_pie_chart.pptx")
chart = deck.charts[0]

# View the full spec
print(json.dumps(chart.spec, indent=2))

# View just the pure Vega-Lite (without x-* extensions)
print(json.dumps(chart.pure_vegalite(), indent=2))
```

To generate other output formats from the specs:

```python
from slidex import generate

# Generate Observable notebook
generate(deck, "observable", "output.omd")

# Generate Dash app
generate(deck, "dash", "app.py")

# Generate PowerPoint
generate(deck, "pptx", "presentation.pptx")
```
