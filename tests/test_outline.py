"""Tests for the compact project outline API and CLI."""

import json

from typer.testing import CliRunner

import lmd
from lmd.cli import app

runner = CliRunner()


def test_outline_api_and_cli(tmp_path):
    (tmp_path / "cells").mkdir()
    (tmp_path / "cells/intro.md").write_text("# Введение\n\nТекст главы.", encoding="utf-8")
    (tmp_path / "manifest.yaml").write_text(
        "schema_version: 1\n"
        "meta: {title: Тестовый отчёт}\n"
        "layout: presets/gost_basic.yaml\n"
        "cells:\n"
        "  - {id: intro, type: text, source: cells/intro.md, bookmarks: [sec1]}\n"
        "  - {id: eq, type: formula, latex: 'x^2+y^2=z^2'}\n"
        "  - id: tbl\n"
        "    type: table\n"
        "    page_layout: a3_landscape\n"
        "    caption: Сводка\n"
        "    headers: [A, B]\n"
        "    rows: [[1, 2]]\n",
        encoding="utf-8",
    )
    data = lmd.outline(tmp_path)
    assert data["title"] == "Тестовый отчёт"
    assert data["mode"] == "portable"
    assert data["cell_count"] == 3
    assert data["cells"][0]["bookmarks"] == ["sec1"]
    assert data["cells"][2]["rows"] == 2 and data["cells"][2]["cols"] == 2
    assert data["cells"][2]["page_layout"] == "a3_landscape"

    text_res = runner.invoke(app, ["outline", str(tmp_path)])
    assert text_res.exit_code == 0, text_res.output
    assert "Тестовый отчёт" in text_res.output and "Сводка" in text_res.output

    json_res = runner.invoke(app, ["outline", str(tmp_path), "--json"])
    assert json_res.exit_code == 0, json_res.output
    parsed = json.loads(json_res.output)
    assert parsed["cell_count"] == 3 and parsed["cells"][1]["type"] == "formula"
