"""Import Word documents into standalone, editable v1 projects."""

from datetime import time
import json
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import BadZipFile

import yaml
from docx import Document
from docx.document import Document as WordDocument
from docx.opc.exceptions import PackageNotFoundError
from docx.oxml.exceptions import InvalidXmlError
from lxml.etree import XMLSyntaxError

from ..errors import LmdError
from ..loader.archive import pack
from ..loader.resolver import load_project
from ..models.layout import PageLayout, PageNumber
from ..models.table import TableData
from ..output import project_directory
from .blocks import attach_captions, body_sections, group_text, read_blocks
from .images import ImageFiles
from .numbering import Numbering
from .pages import read_page
from .paragraphs import document_bookmarks
from .styles import Styles


def _write_yaml(path: Path, values: dict) -> None:
    path.write_text(
        yaml.safe_dump(values, allow_unicode=True, sort_keys=False, width=100),
        encoding="utf-8", newline="\n",
    )


def _metadata(document: WordDocument, warnings: list[str]) -> dict:
    props = document.core_properties
    meta = {}
    for key in ("title", "author", "subject", "keywords", "description", "language"):
        value = getattr(props, "comments" if key == "description" else key)
        if value:
            if len(value) > 255:
                warnings.append(f"Свойство {key} сокращено до 255 символов.")
            meta[key] = value[:255]
    if props.created:
        date = props.created
        meta["date"] = date.isoformat() if date.time() != time.min else date.date().isoformat()
    return meta


def _table_values(table: TableData) -> dict:
    data = table.model_dump(exclude_defaults=True)
    for key in ("headers", "rows"):
        for row in data.get(key, []):
            for index, cell in enumerate(row):
                if cell.keys() == {"text"}:
                    row[index] = cell["text"]
    return data


def _save_cell(root: Path, index: int, block: dict, *, compact: bool = False) -> dict:
    kind = block["type"]
    name = f"{kind}_{index:03}"
    if "markdown" in block:
        md = block.pop("markdown")
        if compact and "\n" not in md and len(md) <= 180 and "~~~" not in md and "```" not in md:
            block["content"] = md
        else:
            block["source"] = f"cells/{index:03}_text.md"
            (root / block["source"]).write_text(md + "\n", encoding="utf-8", newline="\n")
    if kind == "table":
        block["source"] = f"cells/{index:03}_table.yaml"
        _write_yaml(root / block["source"], _table_values(block.pop("data")))
    if kind == "formula":
        latex = block.pop("latex")
        if compact and "\n" not in latex and len(latex) <= 120:
            block["latex"] = latex
        else:
            block["source"] = f"cells/{index:03}_formula.tex"
            (root / block["source"]).write_text(latex + "\n", encoding="utf-8", newline="\n")
    return {"id": name, **{k: v for k, v in block.items() if v is not None}}


def _write_project(
    document: WordDocument,
    root: Path,
    preserve_word: bool = False,
    *,
    simplify_styles: bool = False,
    compact: bool = False,
) -> list[str]:
    (root / "cells").mkdir()
    (root / "assets").mkdir()
    warnings: list[str] = []
    styles = Styles(document, warnings, simplify=simplify_styles)
    numbering = Numbering(document, warnings)
    bookmarks = document_bookmarks(document)
    images = ImageFiles(root, warnings)
    cells = []
    pages = {}
    seen_pages: dict[str, str] = {}
    prev_page_name: str | None = None
    next_sec_idx = 2
    counters = {"table": 0, "figure": 0}
    sections = list(document.sections)
    for index, items in enumerate(body_sections(document, warnings)):
        if index < len(sections):
            page = read_page(sections[index], warnings)
        else:
            warnings.append("Нет описания раздела Word. Использован книжный A4.")
            page = PageLayout(page_number=PageNumber(show=False))
        dumped = page.model_dump(exclude_none=True)
        fp = json.dumps(dumped, sort_keys=True, ensure_ascii=False, separators=(",", ":"))
        if index == 0:
            name = "default"
            pages[name] = dumped
            seen_pages[fp] = name
        elif fp in seen_pages:
            name = seen_pages[fp]
        else:
            name = f"section_{next_sec_idx:03}"
            next_sec_idx += 1
            pages[name] = dumped
            seen_pages[fp] = name
        blocks = list(read_blocks(items, styles, images, warnings, bookmarks))
        start = len(cells)
        for block in group_text(attach_captions(blocks, counters), numbering):
            cells.append(_save_cell(root, len(cells) + 1, block, compact=compact))
        if start == len(cells):
            cells.append(_save_cell(root, start + 1, {"type": "text", "content": ""}, compact=compact))
        if index:
            if name == prev_page_name:
                cells[start]["new_section"] = True
            else:
                cells[start]["page_layout"] = name
        prev_page_name = name
    manifest = {
        "schema_version": 1, "meta": _metadata(document, warnings), "layout": "./layout.yaml",
        "default_page_layout": "default", "math": True, "cells": cells,
    }
    _write_yaml(root / "manifest.yaml", manifest)
    _write_yaml(root / "layout.yaml", {
        "schema_version": 1, "page_layouts": pages, "block_rules": styles.export(),
        **({"numbering": numbering.definitions} if numbering.definitions else {}),
    })
    warnings = list(dict.fromkeys(warnings))
    if preserve_word:
        from ..word_layout import WordLayout
        WordLayout.capture(document, load_project(root)).write(root)
        manifest["word_layout"] = True
        _write_yaml(root / "manifest.yaml", manifest)
        if warnings:
            warnings = ["Следующие ограничения относятся к переносимому режиму (word_layout: false).",
                        *warnings]
    if warnings:
        (root / "import-warnings.txt").write_text("\n".join(warnings) + "\n", encoding="utf-8")
    return warnings


def import_docx(
    source: str | Path, destination: str | Path | None = None, *,
    warnings: list[str] | None = None, preserve_word: bool = False,
    simplify_styles: bool = False, compact: bool = False,
) -> Path:
    """Write a validated project folder or .lmd archive. Existing work is preserved."""
    source = Path(source)
    target = Path(destination) if destination is not None else source.with_suffix(".lmd")
    if source.suffix.lower() != ".docx" or not source.is_file():
        raise LmdError(f"Ожидался существующий файл .docx: {source}")
    if target.suffix.lower() == ".docx":
        raise LmdError("Укажите папку проекта или файл .lmd для результата импорта")
    try:
        document = Document(source)
        if target.suffix.lower() == ".lmd":
            if target.exists() or target.is_symlink():
                raise LmdError(f"Архив уже существует: {target}. Укажите другое имя.")
            with TemporaryDirectory(prefix="lmd-import-") as folder:
                root = Path(folder)
                notes = _write_project(
                    document, root, preserve_word,
                    simplify_styles=simplify_styles, compact=compact,
                )
                pack(root, target)  # Also validates every reference before publication.
        else:
            with project_directory(target) as root:
                notes = _write_project(
                    document, root, preserve_word,
                    simplify_styles=simplify_styles, compact=compact,
                )
                load_project(root)
    except LmdError:
        raise
    except (OSError, BadZipFile, PackageNotFoundError, XMLSyntaxError, InvalidXmlError,
            KeyError, ValueError, IndexError, RuntimeError, OverflowError, yaml.YAMLError) as exc:
        raise LmdError(f"Не удалось импортировать {source.name}. Проверьте DOCX и путь вывода. {exc}") from exc
    if warnings is not None:
        warnings.extend(notes)
    return target
