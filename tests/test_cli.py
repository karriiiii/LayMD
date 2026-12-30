from pathlib import Path

from docx import Document
from typer.testing import CliRunner

from lmd.cli import app

runner = CliRunner()


def run(*args):
    result = runner.invoke(app, list(map(str, args)))
    assert result.exit_code == 0, (result.output, result.exception)
    return result.output


def test_all_commands(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    project = Path("Мой отчёт")
    run("init", project)
    assert (project / "assets").is_dir()
    run("validate", project)
    run("pack", project, "-o", "test.lmd")
    run("validate", "test.lmd")
    run("build", "test.lmd", "--output", "docs/out.docx")
    run("unpack", "test.lmd", "restored")
    run("build", "restored", "result.docx")
    for file in ["docs/out.docx", "result.docx"]:
        assert Document(file).paragraphs[0].text == "Введение"
    monkeypatch.chdir(project)
    run("validate")
    run("pack")
    run("build")
    assert Path("Мой отчёт.docx").is_file()
    assert Path("Мой отчёт.lmd").is_file()


def test_version_flag():
    assert run("--version").strip().startswith("lmd 0.")


def test_readable_errors_and_init_preserves_files(tmp_path):
    run("init", tmp_path)
    file = tmp_path / "cells/01_intro.md"
    file.write_bytes(b"custom")
    result = runner.invoke(app, ["init", str(tmp_path)])
    assert result.exit_code == 1 and file.read_bytes() == b"custom"
    file.rename(file.with_suffix(".bak"))
    for command in ("validate", "build", "pack"):
        result = runner.invoke(app, [command, str(tmp_path)])
        assert result.exit_code == 1
        assert "intro" in result.output and "01_intro.md" in result.output
        assert "Traceback" not in result.output
