"""Command-line entry point for Layout Markdown."""

import json
import sys
from contextlib import contextmanager
from importlib.metadata import PackageNotFoundError, version
from pathlib import Path
from typing import Annotated

import typer
from rich.console import Console

from . import LmdError, build, import_docx, load_project, make_portable, pack, unpack
from .outline import format_outline, outline_data

app = typer.Typer(help="Сборка документов и импорт из Word в Layout Markdown.", no_args_is_help=True)
console = Console(markup=False, highlight=False)
errors = Console(stderr=True, markup=False, highlight=False)

ProjectPath = Annotated[Path, typer.Argument(help="Папка проекта или архив .lmd")]
Folder = Annotated[Path, typer.Argument(help="Папка проекта")]
Destination = Annotated[Path | None, typer.Argument(help="Выходной путь")]
OutputOption = Annotated[Path | None, typer.Option("--output", "-o", help="Выходной путь")]


def _configure_stdio() -> None:
    for stream in (sys.stdout, sys.stderr):
        reconfigure = getattr(stream, "reconfigure", None)
        if reconfigure is None:
            continue
        encoding = (getattr(stream, "encoding", "") or "").lower().replace("_", "-")
        if encoding not in ("utf-8", "utf8"):
            try:
                reconfigure(encoding="utf-8", errors="replace")
            except (OSError, ValueError):
                pass


def _version(show: bool) -> None:
    if show:
        try:
            pkg_version = version("laymd")
        except PackageNotFoundError:
            pkg_version = version("lmd")
        console.print(f"lmd {pkg_version}")
        raise typer.Exit()


@app.callback()
def main(
    show_version: Annotated[bool, typer.Option(
        "--version", callback=_version, is_eager=True, help="Показать версию lmd."
    )] = False,
) -> None:
    """Сборка документов и импорт из Word в Layout Markdown."""
    _configure_stdio()


@contextmanager
def _diagnostics():
    try:
        yield
    except (LmdError, OSError) as exc:
        errors.print(f"Ошибка: {exc}", style="red")
        raise typer.Exit(1) from exc


def _output(argument: Path | None, option: Path | None) -> Path | None:
    if argument is not None and option is not None:
        raise LmdError("Укажите выходной путь один раз")
    return argument or option


def _saved_project(result: Path, notes: list[str]) -> None:
    for note in notes:
        errors.print(f"Предупреждение: {note}", style="yellow")
    console.print(f"Проект сохранён в {result}")


@app.command()
def init(path: Folder = Path(".")) -> None:
    """Создать минимальный проект с базовым оформлением и одной главой."""
    files = {
        "manifest.yaml": (
            "schema_version: 1\n"
            "math: true\n"
            "meta: {title: Новый отчёт, author: ''}\n"
            "layout: ./layout.yaml\n"
            "default_page_layout: default\n"
            "cells:\n"
            "  - id: intro\n"
            "    type: text\n"
            "    source: cells/01_intro.md\n"
        ),
        "layout.yaml": "schema_version: 1\nextends: presets/gost_basic.yaml\n",
        "cells/01_intro.md": "# Введение\n\nЗдесь начинается ваш **отчёт**.\n",
    }
    with _diagnostics():
        for name in files:
            if (path / name).exists():
                raise LmdError(f"Файл уже существует: {path / name}")
        for folder in ("cells", "assets"):
            (path / folder).mkdir(parents=True, exist_ok=True)
        for name, content in files.items():
            with (path / name).open("x", encoding="utf-8", newline="\n") as stream:
                stream.write(content)
        console.print(f"Проект создан в {path}")


@app.command("import-docx")
def import_docx_command(
    source: Annotated[Path, typer.Argument(help="Исходный документ Word (.docx)")],
    destination: Destination = None,
    output: OutputOption = None,
    preserve_word: Annotated[bool, typer.Option(
        "--preserve-word", help="Сохранить исходную разметку Word с гибридным редактированием по ячейкам."
    )] = False,
    simplify_styles: Annotated[bool, typer.Option(
        "--simplify-styles", help="Квантовать отступы и интервалы, чтобы сократить число дублей стилей в layout.yaml."
    )] = False,
    compact: Annotated[bool, typer.Option(
        "--compact", help="Сохранять короткие одноабзацные тексты и формулы прямо в manifest.yaml."
    )] = False,
) -> None:
    """Импортировать DOCX в папку проекта или архив .lmd рядом с исходником."""
    with _diagnostics():
        notes: list[str] = []
        target = _output(destination, output) or source.with_suffix(".lmd")
        result = import_docx(
            source, target, warnings=notes, preserve_word=preserve_word,
            simplify_styles=simplify_styles, compact=compact,
        )
        _saved_project(result, notes)


@app.command("outline")
def outline_command(
    project: ProjectPath = Path("."),
    as_json: Annotated[bool, typer.Option("--json", help="Вывести карту проекта в формате JSON.")] = False,
) -> None:
    """Показать компактную карту ячеек, зон страниц и заголовков проекта."""
    with _diagnostics():
        loaded = load_project(project)
        if as_json:
            console.print(json.dumps(outline_data(loaded), ensure_ascii=False, indent=2))
        else:
            console.print(format_outline(loaded))


@app.command("portable")
def portable_command(
    source: ProjectPath, destination: Destination = None, output: OutputOption = None
) -> None:
    """Создать копию проекта без привязки к разметке Word.

    Укажите папку или архив .lmd. По умолчанию рядом с исходным проектом
    создаётся архив с суффиксом _portable.lmd.
    """
    with _diagnostics():
        notes: list[str] = []
        result = make_portable(source, _output(destination, output), warnings=notes)
        _saved_project(result, notes)


@app.command("validate")
def validate_command(project: ProjectPath = Path(".")) -> None:
    """Проверить структуру проекта и все исходные файлы."""
    with _diagnostics():
        loaded = load_project(project)
        console.print(f"Проверка пройдена. Ячеек в документе: {len(loaded.manifest.cells)}.")


@app.command("build")
def build_command(
    project: ProjectPath = Path("."), destination: Destination = None, output: OutputOption = None
) -> None:
    """Проверить проект и собрать документ Word."""
    with _diagnostics():
        name = project.resolve().name if project.is_dir() else project.stem
        target = _output(destination, output) or Path(f"{name}.docx")
        # A default import followed by a default build can otherwise replace the original.
        if destination is None and output is None and target.exists():
            target = Path(f"{name}_rebuilt.docx")
            index = 2
            while target.exists():
                target = Path(f"{name}_rebuilt_{index}.docx")
                index += 1
        result = build(project, target)
        console.print(f"Документ сохранён в {result}")


@app.command("pack")
def pack_command(
    project: Folder = Path("."), destination: Destination = None, output: OutputOption = None
) -> None:
    """Упаковать папку проекта в переносимый архив .lmd."""
    with _diagnostics():
        default = Path(f"{project.resolve().name}.lmd")
        result = pack(project, _output(destination, output) or default)
        console.print(f"Архив сохранён в {result}")


@app.command("unpack")
def unpack_command(
    archive: Path, destination: Destination = None, output: OutputOption = None
) -> None:
    """Распаковать .lmd в новую или пустую папку."""
    with _diagnostics():
        result = unpack(archive, _output(destination, output) or Path(archive.stem))
        console.print(f"Проект распакован в {result}")


def run() -> None:
    _configure_stdio()
    app()
