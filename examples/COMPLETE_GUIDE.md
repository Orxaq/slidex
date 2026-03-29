# Slidex Examples - Complete Guide

## Table of Contents
1. [Overview](#overview)
2. [Quick Start](#quick-start)
3. [The 7 Examples](#the-7-examples)
4. [Output Formats](#output-formats)
5. [Technical Details](#technical-details)
6. [Running the Examples](#running-the-examples)

## Overview

This directory contains a comprehensive demonstration of Slidex's roundtrip conversion capabilities through 7 progressively complex examples.

**What is Slidex?**
Slidex converts PowerPoint presentations to interactive dashboards and back again using Vega-Lite as an intermediate representation.

**The Roundtrip Pipeline:**
```
PowerPoint → Vega-Lite → PowerPoint
                ↓
          Observable / Dash
```

## Quick Start

### Generate All Examples
```bash
cd /Users/sdevisch/dev/slidex
python examples/roundtrip_examples.py
```

This creates 14 PowerPoint files (7 originals + 7 roundtrips) and demonstrates 100% data fidelity.

### Generate All Formats from One Example
```bash
python examples/demo_all_formats.py
```

This generates 5 files in different formats:
- Vega-Lite JSON (extended + pure)
- Observable notebook
- Dash Python app  
- PowerPoint presentation

### Try with Your Own File
```bash
python examples/demo_all_formats.py path/to/your/presentation.pptx
```

## The 7 Examples

### 1. Simple Bar Chart ⭐
**File:** `example_1_simple_bar.pptx`

The simplest possible case: a vertical bar chart with one data series.

```
Q1 Sales Performance
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
Jan: 23.5
Feb: 30.2
Mar: 28.7
```

**Vega-Lite Structure:**
```json
{
  "mark": "bar",
  "encoding": {
    "x": {"field": "category", "type": "nominal"},
    "y": {"field": "Revenue", "type": "quantitative"}
  }
}
```

**Learn:** Basic category → value mapping

---

### 2. Multi-Series Bar Chart ⭐⭐
**File:** `example_2_multi_series_bar.pptx`

Grouped bars comparing two data series side-by-side.

```
Sales vs Target Comparison
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
        Actual  Target
Q1:      120     130
Q2:      145     150
Q3:      167     170
Q4:      189     185
```

**Vega-Lite Structure:**
```json
{
  "mark": "bar",
  "encoding": {
    "x": {"field": "category", "type": "nominal"},
    "y": {"field": "value", "type": "quantitative"},
    "color": {"field": "series", "type": "nominal"}
  }
}
```

**Learn:** Long-form data structure, color encoding for series

---

### 3. Horizontal Bar Chart ⭐⭐
**File:** `example_3_horizontal_bar.pptx`

Horizontal bars ideal for categorical comparisons with longer labels.

```
Market Share by Region
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
North America    ████████████████████████ 35.2%
Europe           ███████████████████ 28.4%
Asia Pacific     ███████████████ 22.1%
Latin America    ██████ 9.5%
MEA              ███ 4.8%
```

**Vega-Lite Structure:**
```json
{
  "mark": "bar",
  "encoding": {
    "x": {"field": "Market Share %", "type": "quantitative"},
    "y": {"field": "category", "type": "nominal"}
  }
}
```

**Learn:** Axis orientation swap (x/y reversed)

---

### 4. Line Chart ⭐⭐⭐
**File:** `example_4_line_chart.pptx`

Time series data showing trends over time.

```
Website Traffic Growth
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
     ╱╲    
   ╱    ╲  ╱
  ╱      ╲╱ 
 ╱         
45→52→48→67→73→89
```

**Vega-Lite Structure:**
```json
{
  "mark": "line",
  "encoding": {
    "x": {"field": "category", "type": "nominal"},
    "y": {"field": "Visitors (thousands)", "type": "quantitative"}
  }
}
```

**Learn:** Line chart conversion, trend visualization

---

### 5. Pie Chart ⭐⭐⭐
**File:** `example_5_pie_chart.pptx`

Proportional visualization showing part-to-whole relationships.

```
Revenue by Product Category
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
    ╱────╲
   │ 42.5%│ Software
   │ 28.3%│ Hardware
   │ 15.7%│ Services
   │ 10.2%│ Consulting
    ╲ 3.3%╱ Other
```

**Vega-Lite Structure:**
```json
{
  "mark": {"type": "arc"},
  "encoding": {
    "theta": {"field": "Revenue", "type": "quantitative"},
    "color": {"field": "category", "type": "nominal"}
  }
}
```

**Learn:** Arc marks, theta encoding (different from x/y)

---

### 6. Stacked Area Chart ⭐⭐⭐⭐
**File:** `example_6_stacked_area.pptx`

Cumulative visualization of multiple series over time.

```
Resource Allocation Over Time
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
          Operations
          Sales
          Marketing
          Engineering
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
Q1   Q2   Q3   Q4
```

**Vega-Lite Structure:**
```json
{
  "mark": "area",
  "encoding": {
    "x": {"field": "category", "type": "nominal"},
    "y": {"field": "value", "type": "quantitative", "stack": true},
    "color": {"field": "series", "type": "nominal"}
  }
}
```

**Learn:** Stacking attribute, 4 series × 4 categories = 16 data points

---

### 7. Multi-Series Line Chart ⭐⭐⭐⭐⭐
**File:** `example_7_multi_series_line.pptx`

The most complex example: 3 product lines tracked over 8 months.

```
Product Performance Comparison
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
                      ╱─── Product A
                  ╱──╱
              ╱──╱  ╱─── Product B
          ╱──╱  ╱─╱
      ╱──╱  ╱─╱ ╱─── Product C
  ╱──╱  ╱─╱ ╱─╱
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
Jan Feb Mar Apr May Jun Jul Aug
```

**Vega-Lite Structure:**
```json
{
  "mark": "line",
  "encoding": {
    "x": {"field": "category", "type": "nominal"},
    "y": {"field": "value", "type": "quantitative"},
    "color": {"field": "series", "type": "nominal"}
  }
}
```

**Learn:** Large dataset (24 points), multi-series trends

---

## Output Formats

### 1. Vega-Lite JSON
Standard Vega-Lite specification with optional `x-slide-*` extensions.

**Extended version:**
```json
{
  "$schema": "https://vega.github.io/schema/vega-lite/v5.json",
  "mark": "bar",
  "encoding": {...},
  "data": {"values": [...]},
  "x-slide-title": "Sales Report",
  "x-source-ref": "slide:1/chart:1"
}
```

**Pure version:** Same but without `x-*` fields (standard Vega-Lite)

**Use cases:**
- Embed in web pages
- Edit in Vega Editor
- Process with vl-convert
- Store in databases

### 2. Observable Notebook (.omd)
Framework markdown format for Observable notebooks.

**Structure:**
```markdown
---
title: My Presentation
---

## Chart 1

```js
const data_s1 = [...];
```

```js
Inputs.table(data_s1)
```
```

**Use cases:**
- Interactive exploration
- Share on observablehq.com
- Add custom visualizations
- Combine with other datasets

### 3. Dash Application (.py)
Python file with a complete Plotly Dash web application.

**Structure:**
```python
from dash import Dash, html, dcc
import plotly.express as px

app = Dash(__name__)
df_s1 = pd.DataFrame([...])
fig_s1 = px.pie(df_s1, values="Revenue", names="category")

app.layout = html.Div([...])

if __name__ == "__main__":
    app.run(debug=True)
```

**Use cases:**
- Interactive dashboards
- Real-time data updates
- Custom interactivity
- Deploy to web servers

**Run it:**
```bash
python examples/output/example_5_pie_chart_dash.py
# Visit http://127.0.0.1:8050
```

### 4. PowerPoint (.pptx)
Native PowerPoint file with embedded charts.

**Features:**
- Native chart objects (editable in PowerPoint)
- Preserves data and formatting
- Maintains chart types
- Supports roundtrip conversion

## Technical Details

### Supported Chart Types

| PowerPoint | Vega-Lite | Example |
|------------|-----------|---------|
| Column Clustered | `bar` | 1, 2 |
| Bar Clustered (Horizontal) | `bar` (swapped axes) | 3 |
| Line / Line with Markers | `line` | 4, 7 |
| Pie | `arc` | 5 |
| Area Stacked | `area` (with stack) | 6 |
| XY Scatter | `point` | (partial support) |

### Data Structures

**Single Series:**
```json
[
  {"category": "A", "Revenue": 100},
  {"category": "B", "Revenue": 150}
]
```

**Multi Series:**
```json
[
  {"category": "A", "series": "Product 1", "value": 100},
  {"category": "A", "series": "Product 2", "value": 120},
  {"category": "B", "series": "Product 1", "value": 150},
  {"category": "B", "series": "Product 2", "value": 130}
]
```

**Pie/Arc:**
```json
[
  {"category": "Software", "Revenue": 42.5},
  {"category": "Hardware", "Revenue": 28.3}
]
```

### Encoding Patterns

**Bar/Line/Area:**
- `x`: category (nominal)
- `y`: value (quantitative)
- `color`: series (nominal) - for multi-series
- `stack`: true - for stacked charts

**Horizontal Bar:**
- Swap x and y axes
- `x`: value (quantitative)
- `y`: category (nominal)

**Pie/Arc:**
- `theta`: value (quantitative)
- `color`: category (nominal)

### Extensions

Slidex adds custom fields to Vega-Lite specs:

- `x-slide-title`: Slide title text
- `x-source-ref`: Reference to source slide/chart (e.g., "slide:1/chart:1")
- `x-slide-bullets`: Bullet points (future)
- `x-slide-layout`: Layout information (future)

These fields are preserved during roundtrip but ignored by standard Vega-Lite renderers.

## Running the Examples

### Prerequisites
```bash
# Create virtual environment
python3 -m venv .venv
source .venv/bin/activate  # or `.venv/bin/activate` on Windows

# Install slidex with all dependencies
pip install -e ".[dev]"
```

### Generate All Examples
```bash
python examples/roundtrip_examples.py
```

**Output:**
- 7 original PowerPoint files
- 7 roundtrip PowerPoint files  
- Verification of 100% data fidelity

### Multi-Format Demo
```bash
python examples/demo_all_formats.py [input.pptx]
```

**Output in `examples/output/`:**
- `*_spec.json` - Extended Vega-Lite
- `*_spec_pure.json` - Pure Vega-Lite
- `*.omd` - Observable notebook
- `*_dash.py` - Dash application
- `*_generated.pptx` - PowerPoint

### Use as a Library

```python
from slidex import ingest, generate

# Ingest PowerPoint
deck = ingest("presentation.pptx")

# Examine the specs
for chart in deck.charts:
    print(f"Chart: {chart.title}")
    print(f"Mark: {chart.mark}")
    print(f"Data points: {len(chart.data_values)}")

# Generate different formats
generate(deck, "pptx", "output.pptx")
generate(deck, "observable", "notebook.omd")
generate(deck, "dash", "app.py")
```

### Verify Roundtrip

```python
from slidex import ingest

# Original
deck1 = ingest("original.pptx")
chart1 = deck1.charts[0]

# After roundtrip
deck2 = ingest("roundtrip.pptx")
chart2 = deck2.charts[0]

# Compare
assert chart1.mark == chart2.mark
assert len(chart1.data_values) == len(chart2.data_values)
assert chart1.spec["encoding"] == chart2.spec["encoding"]
```

## Results

All 7 examples achieve:
- ✓ 100% successful roundtrip
- ✓ 100% data fidelity
- ✓ 100% chart type preservation
- ✓ 67 total data points processed

## Files Generated

```
examples/
├── roundtrip_examples.py          # Main script
├── demo_all_formats.py            # Multi-format demo
├── README.md                      # Examples overview
├── EXAMPLES_SUMMARY.md            # Execution summary
├── COMPLETE_GUIDE.md              # This file
│
├── example_1_simple_bar.pptx
├── example_1_simple_bar_roundtrip.pptx
│
├── example_2_multi_series_bar.pptx
├── example_2_multi_series_bar_roundtrip.pptx
│
├── example_3_horizontal_bar.pptx
├── example_3_horizontal_bar_roundtrip.pptx
│
├── example_4_line_chart.pptx
├── example_4_line_chart_roundtrip.pptx
│
├── example_5_pie_chart.pptx
├── example_5_pie_chart_roundtrip.pptx
│
├── example_6_stacked_area.pptx
├── example_6_stacked_area_roundtrip.pptx
│
├── example_7_multi_series_line.pptx
├── example_7_multi_series_line_roundtrip.pptx
│
└── output/
    ├── example_5_pie_chart_spec.json
    ├── example_5_pie_chart_spec_pure.json
    ├── example_5_pie_chart.omd
    ├── example_5_pie_chart_dash.py
    └── example_5_pie_chart_generated.pptx
```

## Next Steps

1. **Open the PowerPoint files** to see the charts
2. **Run the roundtrip script** to verify conversion fidelity
3. **Try the multi-format demo** to see all output types
4. **Use your own presentations** as input
5. **Modify the Vega-Lite specs** and regenerate PowerPoint

## Learn More

- **Vega-Lite Documentation:** https://vega.github.io/vega-lite/
- **Vega Editor:** https://vega.github.io/editor/
- **Observable:** https://observablehq.com
- **Plotly Dash:** https://dash.plotly.com
- **python-pptx:** https://python-pptx.readthedocs.io/
