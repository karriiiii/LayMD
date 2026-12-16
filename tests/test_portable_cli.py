"""Convert preserved-layout projects via the CLI without modifying their sources."""

from pathlib import Path
from zipfile import ZipFile

import pytest
from docx import Document
from typer.testing import CliRunner

import lmd
from lmd.cli import app

runner = CliRunner()


def _run(*args, status=0):
    result = runner.invoke(app, ["portable", *map(str, args)])
    assert result.exit_code == status, (result.output, result.exception)
    if status:
        assert "Ошибка" in result.stderr and "Traceback" not in result.output
    return result


@pytest.fixture
def project(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    original = Path("input.docx")
    doc = Document()
    doc.core_properties.title = "Проверка преобразования"
    doc.add_heading("Введение", level=1)
    doc.add_paragraph("Начальная версия")
    doc.save(original)
    root = lmd.import_docx(original, Path("Проекты") / "Отчёт", preserve_word=True)
    original.rename("moved.backup")
    assert lmd.load_project(root).manifest.word_layout
    return root


def _contents(source):
    if source.is_file():
        return source.read_bytes()
    return {
        path.relative_to(source): path.read_bytes() if path.is_file() else None
        for path in source.rglob("*")
    }


@pytest.mark.parametrize("archived", [False, True], ids=["folder", "archive"])
@pytest.mark.parametrize("option", [None, "-o", "--output"])
def test_portable_source_and_destination_formats(project, archived, option):
    source = lmd.pack(project, project.with_suffix(".lmd")) if archived else project
    before = _contents(source)
    if option == "-o":
        target = Path("Копии") / "Результат.lmd"
        _run(source, option, target)
        with ZipFile(target) as archive:
            assert not any(name.startswith("word-layout/") for name in archive.namelist())
    else:
        target = Path("Отдельная папка")
        _run(source, *([option] if option else []), target)
        assert target.is_dir() and not (target / "word-layout").exists()
    assert _contents(source) == before
    assert not lmd.load_project(target).manifest.word_layout
    result = Document(lmd.build(target, "converted.docx"))
    assert result.core_properties.title == "Проверка преобразования"
    assert [p.text for p in result.paragraphs] == ["Введение", "Начальная версия"]


@pytest.mark.parametrize("archived", [False, True], ids=["folder", "archive"])
def test_default_name_and_no_overwrite(project, archived):
    source = lmd.pack(project, project.with_suffix(".lmd")) if archived else project
    target = source.with_name("Отчёт_portable.lmd")
    original = _contents(source)
    _run(source)
    assert target.is_file()
    assert not lmd.load_project(target).manifest.word_layout
    preserved = target.read_bytes()
    _run(source, status=1)
    assert _contents(source) == original and target.read_bytes() == preserved


def test_portable_copy_can_be_edited_after_moving_original(project):
    target = Path("edit")
    _run(project, target)
    project.rename("unavailable")
    text = next(
        path for path in (target / "cells").glob("*.md")
        if "Начальная версия" in path.read_text(encoding="utf-8")
    )
    with text.open("a", encoding="utf-8") as file:
        file.write("\n\nДобавленный **абзац**\n")
    result = Document(lmd.build(target, "edit.docx"))
    assert any(p.text == "Добавленный абзац" for p in result.paragraphs)


def test_destination_conflict_leaves_project_intact(project):
    before = _contents(project)
    result = _run(project, "first", "-o", "second.lmd", status=1)
    assert "один раз" in result.stderr
    assert not Path("first").exists() and not Path("second.lmd").exists()
    assert _contents(project) == before


@pytest.mark.parametrize("archived", [False, True], ids=["folder", "archive"])
def test_reject_in_place_conversion(project, archived):
    source = lmd.pack(project, project.with_suffix(".lmd")) if archived else project
    before = _contents(source)
    _run(source, "--output", source, status=1)
    assert _contents(source) == before


def test_broken_input_does_not_publish_anything(project):
    (project / "manifest.yaml").write_bytes(b"cells: [")
    before = _contents(project)
    _run(project, "-o", "broken.lmd", status=1)
    assert not Path("broken.lmd").exists()
    assert _contents(project) == before


def test_conversion_notes_go_to_stderr(monkeypatch):
    def convert(source, destination, *, warnings):
        assert source == Path("source.lmd") and destination == Path("result")
        warnings.append("Проверка вывода")
        return destination

    monkeypatch.setattr("lmd.cli.make_portable", convert)
    result = _run("source.lmd", "result")
    assert "Предупреждение" in result.stderr and "Проверка вывода" in result.stderr
    assert "Проверка вывода" not in result.stdout and "result" in result.stdout
