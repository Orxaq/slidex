# src/slidex/cli.py
"""Click CLI for slidex — ingest, generate, and convert commands."""

from __future__ import annotations

import json
import sys
from pathlib import Path

import click

from slidex import __version__


@click.group()
@click.version_option(version=__version__)
def main() -> None:
    """PowerPoint to interactive dashboard roundtrip via Vega-Lite."""


@main.command()
@click.argument("input_path", type=click.Path(exists=True, path_type=Path))
@click.option("-o", "--output", type=click.Path(path_type=Path), default=None,
              help="Output JSON file. Prints to stdout if omitted.")
def ingest(input_path: Path, output: Path | None) -> None:
    """Ingest a PowerPoint file into a Deck (JSON IR)."""
    from slidex.ingest import ingest as do_ingest

    deck = do_ingest(input_path)
    json_str = deck.model_dump_json(indent=2)

    if output is not None:
        output.write_text(json_str)
        click.echo(f"Wrote {output}")
    else:
        click.echo(json_str)


@main.command()
@click.argument("deck_json", type=click.Path(exists=True, path_type=Path))
@click.option("--format", "fmt", required=True,
              type=click.Choice(["observable", "dash", "pptx"]),
              help="Output format.")
@click.option("-o", "--output", required=True, type=click.Path(path_type=Path),
              help="Output file path.")
def generate(deck_json: Path, fmt: str, output: Path) -> None:
    """Generate output from a Deck JSON file."""
    from slidex.generate import generate as do_generate
    from slidex.ir import Deck

    deck = Deck.model_validate_json(deck_json.read_text())
    do_generate(deck, format=fmt, output=output)
    click.echo(f"Wrote {output}")


@main.command()
@click.argument("input_path", type=click.Path(exists=True, path_type=Path))
@click.option("--format", "fmt", required=True,
              type=click.Choice(["observable", "dash", "pptx"]),
              help="Output format.")
@click.option("-o", "--output", required=True, type=click.Path(path_type=Path),
              help="Output file path.")
def convert(input_path: Path, fmt: str, output: Path) -> None:
    """Ingest a PowerPoint file and generate output in one step."""
    from slidex.generate import generate as do_generate
    from slidex.ingest import ingest as do_ingest

    deck = do_ingest(input_path)
    do_generate(deck, format=fmt, output=output)
    click.echo(f"Wrote {output}")
