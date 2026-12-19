from pathlib import Path
from zipfile import ZipFile

import pytest
import yaml

from lmd import LmdError, load_project
from lmd.models.layout import deep_merge


def save(path: Path, **fields):
    path.write_text(yaml.safe_dump({"schema_version": 1, **fields}), encoding="utf-8")


@pytest.fixture
def project(tmp_path):
    save(tmp_path / "manifest.yaml", cells=[{"id": "first", "type": "text", "content": "Hi"}])
    save(tmp_path / "layout.yaml", extends="presets/gost_basic.yaml")
    return tmp_path


def test_deep_merge_replaces_values_without_mutation():
    base = {"nested": {"a": [1, 2], "b": 2, "c": 3}}
    result = deep_merge(base, {"nested": {"a": [3], "b": None}})
    assert result == {"nested": {"a": [3], "b": None, "c": 3}}
    assert base["nested"] == {"a": [1, 2], "b": 2, "c": 3}


def test_chained_layout(project):
    folder = project / "styles"
    folder.mkdir()
    save(folder / "base.yaml", extends="presets/gost.yaml", block_rules={"body": {"size_pt": 12}})
    save(folder / "local.yaml", extends="base.yaml", block_rules={"h2": {"color_hex": "#000099"}})
    save(project / "layout.yaml", extends="styles/local.yaml",
         page_layouts={"a3_landscape": {"margins_mm": {"right": 25}}})
    layout = load_project(project).layout
    page = layout.page_layouts["a3_landscape"]
    assert page.dimensions_mm == (420, 297)
    assert page.usable_width_mm == 365
    rule = layout.block_rules["h2"]
    assert rule.color_hex == "#000099" and rule.bold and rule.size_pt == 12


def test_cycle(project):
    save(project / "base.yaml", extends="layout.yaml")
    save(project / "layout.yaml", extends="base.yaml")
    with pytest.raises(LmdError, match=r"Цикл extends: layout.yaml -> base.yaml -> layout.yaml"):
        load_project(project)


@pytest.mark.parametrize("fields,problem", [
    ({"page_layouts": {"default": {"margins_mm": {"left": 200}}}}, "margins_mm"),
    ({"page_layouts": {"default": {"page_number": {"show": "true"}}}}, "show"),
    ({"captions": {"table": {"template": "{unknown}"}}}, "template"),
    ({"block_rules": {"body": {"typo": 1}}}, "typo"),
    ({"schema_version": True}, "schema_version"),
])
def test_bad_layout(project, fields, problem):
    save(project / "layout.yaml", extends="presets/gost_basic.yaml", **fields)
    with pytest.raises(LmdError, match=problem):
        load_project(project)


@pytest.mark.parametrize("cell,problem", [
    ({"type": "text", "content": "x", "source": "cells/x.md"}, "content"),
    ({"type": "text", "source": "../outside.md"}, "cells/"),
    ({"type": "text", "source": "assets/file.md"}, "cells/"),
    ({"type": "text", "content": "control\x01"}, "XML"),
    ({"type": "image", "source": "assets/file.bmp"}, "png"),
    ({"type": "image", "source": "assets/a.png", "width_percent": 101}, "width_percent"),
    ({"type": "image", "source": "assets/a.png", "width_cm": 3, "width_percent": 75}, "width_cm"),
    ({"type": "table", "data": {"rows": [[1, 2], [3]]}}, "rows"),
    ({"type": "page_break", "n": 3}, "n"),
])
def test_bad_cells(project, cell, problem):
    save(project / "manifest.yaml", cells=[{"id": "first", **cell}])
    with pytest.raises(LmdError, match=problem):
        load_project(project)


def test_duplicate_id(project):
    save(project / "manifest.yaml", cells=[{"id": "same", "type": "page_break"}] * 2)
    with pytest.raises(LmdError, match="id.*same"):
        load_project(project)


@pytest.mark.parametrize("bad_text, problem", [
    ("cells: []\ncells: []", "Повтор ключа 'cells'"),
    ("cells: [{id: a, id: b, type: page_break}]", "Повтор ключа 'id'"),
    ("meta: {date: 2026-02-30}\ncells: []", "manifest.yaml"),
])
def test_invalid_yaml(project, bad_text, problem):
    (project / "manifest.yaml").write_text("schema_version: 1\n" + bad_text, encoding="utf-8")
    with pytest.raises(LmdError, match=problem):
        load_project(project)


def test_duplicate_json_key(project):
    (project / "cells").mkdir()
    (project / "cells/t.json").write_bytes(b'{"rows": [[1]], "rows": [[2]]}')
    save(project / "manifest.yaml", cells=[{"id": "t", "type": "table", "source": "cells/t.json"}])
    with pytest.raises(LmdError, match="t.json.*Повтор ключа 'rows'"):
        load_project(project)


def test_markdown_column_limit_during_validation(project):
    table = "| A " * 64 + "|\n" + "|---" * 64 + "|"
    save(project / "manifest.yaml", cells=[{"id": "wide", "type": "text", "content": table}])
    with pytest.raises(LmdError, match="wide.*64.*63"):
        load_project(project)


def test_multiple_problems(project):
    (project / "assets").mkdir()
    (project / "assets/p.png").write_bytes(b"broken")
    save(project / "manifest.yaml", default_page_layout="ghost", cells=[
        {"id": "intro", "type": "text", "source": "cells/x.md", "role": "typo"},
        {"id": "photo", "type": "image", "source": "assets/p.png", "page_layout": "wide"},
        {"id": "stats", "type": "table", "source": "cells/stats.yaml"},
    ])
    with pytest.raises(LmdError) as exc:
        load_project(project)
    for token in ["ghost", "intro", "typo", "x.md", "photo", "p.png", "wide", "stats.yaml"]:
        assert token in str(exc.value)


@pytest.mark.parametrize("name", ["../layout.yaml", "/external/layout.yaml", "C:/outside.yaml"])
def test_archives_only_use_bundled_layouts(tmp_path, name):
    file = tmp_path / "sample.lmd"
    with ZipFile(file, "w") as zip_file:
        zip_file.writestr("manifest.yaml", "schema_version: 1\ncells: []")
        zip_file.writestr("layout.yaml", f"schema_version: 1\nextends: {name}")
    with pytest.raises(LmdError, match="архив"):
        load_project(file)


def test_meta_date_validation_and_friendly_hints(project):
    save(project / "manifest.yaml", meta={"date": "not-a-date"}, cells=[])
    with pytest.raises(LmdError, match="ISO 8601"):
        load_project(project)

    (project / "layout.yaml").write_text(
        "schema_version: 1\nextends: presets/gost_basic.yaml\n"
        "block_rules:\n  body:\n    color_hex: 000000\n",
        encoding="utf-8",
    )
    save(project / "manifest.yaml", cells=[])
    with pytest.raises(LmdError, match="кавычки"):
        load_project(project)

    save(project / "layout.yaml", extends="presets/gost_basic.yaml")
    save(project / "manifest.yaml", formatting="formatting.json", cells=[])
    with pytest.raises(LmdError, match="0.5.0"):
        load_project(project)
