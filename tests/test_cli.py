# tests/test_cli.py
"""Tests for the slidex CLI."""

from __future__ import annotations

import json
from pathlib import Path

import pytest
from click.testing import CliRunner

from slidex.cli import main


@pytest.fixture
def runner() -> CliRunner:
    return CliRunner()


class TestIngestCommand:
    def test_ingest_creates_json(
        self, runner: CliRunner, single_chart_pptx: Path, tmp_path: Path
    ):
        out = tmp_path / "deck.json"
        result = runner.invoke(main, ["ingest", str(single_chart_pptx), "-o", str(out)])
        assert result.exit_code == 0, result.output
        assert out.exists()

    def test_ingest_json_is_valid(
        self, runner: CliRunner, single_chart_pptx: Path, tmp_path: Path
    ):
        out = tmp_path / "deck.json"
        runner.invoke(main, ["ingest", str(single_chart_pptx), "-o", str(out)])
        data = json.loads(out.read_text())
        assert data["name"] == "single_chart"
        assert len(data["charts"]) == 1

    def test_ingest_stdout(self, runner: CliRunner, single_chart_pptx: Path):
        result = runner.invoke(main, ["ingest", str(single_chart_pptx)])
        assert result.exit_code == 0
        data = json.loads(result.output)
        assert "charts" in data

    def test_ingest_missing_file(self, runner: CliRunner):
        result = runner.invoke(main, ["ingest", "/nonexistent.pptx"])
        assert result.exit_code != 0


class TestGenerateCommand:
    def test_generate_observable(
        self, runner: CliRunner, single_chart_pptx: Path, tmp_path: Path
    ):
        deck_json = tmp_path / "deck.json"
        runner.invoke(main, ["ingest", str(single_chart_pptx), "-o", str(deck_json)])

        out = tmp_path / "notebook.md"
        result = runner.invoke(
            main, ["generate", str(deck_json), "--format", "observable", "-o", str(out)]
        )
        assert result.exit_code == 0, result.output
        assert out.exists()
        assert "## Q3 Revenue Overview" in out.read_text()

    def test_generate_pptx(
        self, runner: CliRunner, single_chart_pptx: Path, tmp_path: Path
    ):
        deck_json = tmp_path / "deck.json"
        runner.invoke(main, ["ingest", str(single_chart_pptx), "-o", str(deck_json)])

        out = tmp_path / "output.pptx"
        result = runner.invoke(
            main, ["generate", str(deck_json), "--format", "pptx", "-o", str(out)]
        )
        assert result.exit_code == 0, result.output
        assert out.exists()

    def test_generate_invalid_format(
        self, runner: CliRunner, single_chart_pptx: Path, tmp_path: Path
    ):
        deck_json = tmp_path / "deck.json"
        runner.invoke(main, ["ingest", str(single_chart_pptx), "-o", str(deck_json)])

        result = runner.invoke(
            main, ["generate", str(deck_json), "--format", "invalid", "-o", "/tmp/x"]
        )
        assert result.exit_code != 0


class TestConvertCommand:
    def test_convert_pptx_to_observable(
        self, runner: CliRunner, single_chart_pptx: Path, tmp_path: Path
    ):
        out = tmp_path / "notebook.md"
        result = runner.invoke(
            main,
            ["convert", str(single_chart_pptx), "--format", "observable", "-o", str(out)],
        )
        assert result.exit_code == 0, result.output
        assert out.exists()
        assert "## Q3 Revenue Overview" in out.read_text()

    def test_convert_pptx_to_pptx(
        self, runner: CliRunner, single_chart_pptx: Path, tmp_path: Path
    ):
        out = tmp_path / "roundtrip.pptx"
        result = runner.invoke(
            main,
            ["convert", str(single_chart_pptx), "--format", "pptx", "-o", str(out)],
        )
        assert result.exit_code == 0, result.output
        assert out.exists()


class TestVersion:
    def test_version(self, runner: CliRunner):
        result = runner.invoke(main, ["--version"])
        assert "0.1.0" in result.output
