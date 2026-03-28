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

generate(deck, format="observable", output="quarterly_review.md")
```

### Generate a Dash app

```python
from slidex import generate

generate(deck, format="dash", output="app.py")
```

### Roundtrip back to PowerPoint

```python
from slidex import generate

generate(deck, format="pptx", output="quarterly_review_v2.pptx")
```

## CLI

```bash
slidex ingest quarterly_review.pptx -o deck.json
slidex generate deck.json --format observable -o notebook.md
slidex convert quarterly_review.pptx --format dash -o app.py
```
