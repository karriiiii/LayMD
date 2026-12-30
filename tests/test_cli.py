import os
import subprocess
import sys
from pathlib import Path

from docx import Document
from typer.testing import CliRunner

from lmd.cli import app

runner = CliRunner()
SAMPLE = Path(__file__).resolve().parents[1] / "examples" / "sample_report"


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


def test_cli_handles_cp1252_stdio(tmp_path):
    env = os.environ.copy()
    env["PYTHONIOENCODING"] = "cp1252"
    env.pop("PYTHONUTF8", None)

    def invoke(*args):
        return subprocess.run(
            [sys.executable, "-m", "lmd", *args],
            env=env,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
        )

    help_res = invoke("--help")
    assert help_res.returncode == 0, help_res.stderr.decode("utf-8", errors="replace")

    val_res = invoke("validate", str(SAMPLE))
    assert val_res.returncode == 0, val_res.stderr.decode("utf-8", errors="replace")
    assert "Проверка пройдена" in val_res.stdout.decode("utf-8")

    out_docx = tmp_path / "out.docx"
    build_res = invoke("build", str(SAMPLE), "-o", str(out_docx))
    assert build_res.returncode == 0, build_res.stderr.decode("utf-8", errors="replace")
    assert out_docx.is_file()

    err_res = invoke("validate", str(tmp_path / "missing"))
    assert err_res.returncode == 1
    stderr_text = err_res.stderr.decode("utf-8")
    assert "Ошибка" in stderr_text
    assert "UnicodeEncodeError" not in stderr_text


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
