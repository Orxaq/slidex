# slidex

PowerPoint to interactive dashboard roundtrip via Vega-Lite.

## Install

```bash
pip install slidex
```

For Dash output support:

```bash
pip install "slidex[dash]"
```

## Quick Start

### Ingest a PowerPoint file

```python
from slidex import ingest

deck = ingest("quarterly_review.pptx")
print(f"Found {len(deck.charts)} charts across {deck.name}")
```

### Generate an Observable notebook

```python
from slidex import generate

generate(deck, fmt="observable", output="quarterly_review.md")
```

### Generate a Dash app

```python
from slidex import generate

generate(deck, fmt="dash", output="app.py")
```

### Roundtrip back to PowerPoint

```python
from slidex import generate

generate(deck, fmt="pptx", output="quarterly_review_v2.pptx")
```

## CLI

```bash
slidex ingest quarterly_review.pptx -o deck.json
slidex generate deck.json --format observable -o notebook.md
slidex convert quarterly_review.pptx --format dash -o app.py
```

## Limitations

- **Chart-only ingestion:** The ingest pipeline extracts chart data from slides. Bullet text and non-chart content are not currently extracted from PPTX files (the `x-slide-bullets` extension field can be populated manually in the IR).
- **Pie charts in Observable:** Observable Plot has no built-in arc mark, so pie charts render as data tables in Observable output. Dash and PPTX output handle pie charts natively.
