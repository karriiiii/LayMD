"""Load and check every input before creating a Word document."""

import json
import re
from dataclasses import dataclass, field
from pathlib import Path, PureWindowsPath
from struct import error as StructError
from typing import TYPE_CHECKING, Any, TypeVar

import yaml
from docx.image.exceptions import (
    InvalidImageStreamError,
    UnexpectedEndOfFileError,
    UnrecognizedImageError,
)
from docx.image.image import Image
from markdown_it.tree import SyntaxTreeNode
from pydantic import BaseModel, ValidationError

from ..equations import MATH_TYPES, Equations
from ..errors import LmdError
from ..models.layout import Layout, deep_merge
from ..models.manifest import FormulaCell, ImageCell, Manifest, TableCell, TextCell
from ..models.table import TableData
from .archive import open_project
from .markdown import parse_markdown, split_math

if TYPE_CHECKING:
    from ..word_layout import WordLayout

Model = TypeVar("Model", bound=BaseModel)
_PRESET = Path(__file__).resolve().parents[1] / "presets" / "gost_basic.yaml"
_PRESETS = {"gost", "gost_basic", "presets/gost.yaml", "presets/gost_basic.yaml"}
_INVALID_XML = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]")


@dataclass
class Project:
    """In-memory snapshot, independent of the lifetime of an extracted ZIP."""

    manifest: Manifest
    layout: Layout
    external_layout: bool = False
    texts: dict[str, str] = field(default_factory=dict)
    markdown: dict[str, SyntaxTreeNode] = field(default_factory=dict, repr=False)
    tables: dict[str, TableData] = field(default_factory=dict)
    images: dict[str, bytes] = field(default_factory=dict, repr=False)
    word_layout: "WordLayout | None" = field(default=None, repr=False)
    equations: Equations = field(default_factory=Equations, repr=False)
    table_parts: dict[str, list[tuple[str, str]]] = field(default_factory=dict, repr=False)


def _check_strings(value: Any, path: Path) -> None:
    if isinstance(value, str) and _INVALID_XML.search(value):
        raise LmdError(f"{path}: недопустимый символ XML в тексте")
    if isinstance(value, dict):
        for key, item in value.items():
            _check_strings(key, path)
            _check_strings(item, path)
    elif isinstance(value, list):
        for item in value:
            _check_strings(item, path)


class _YamlLoader(yaml.SafeLoader):
    def compose_mapping_node(self, anchor):
        # Check explicit keys before PyYAML flattens merges such as <<: *a4.
        node = super().compose_mapping_node(anchor)
        seen = set()
        for key, _ in node.value:
            if not isinstance(key, yaml.ScalarNode):
                raise ValueError(f"Некорректный ключ в строке {key.start_mark.line + 1}")
            if key.value in seen:
                raise ValueError(f"Повтор ключа {key.value!r} в строке {key.start_mark.line + 1}")
            seen.add(key.value)
        return node


def _json_object(pairs: list[tuple[str, Any]]) -> dict:
    result = {}
    for key, value in pairs:
        if key in result:
            raise ValueError(f"Повтор ключа {key!r}")
        result[key] = value
    return result


def _read(path: Path) -> dict:
    try:
        raw = path.read_text(encoding="utf-8-sig")
        if path.suffix.lower() == ".json":
            data = json.loads(raw, object_pairs_hook=_json_object)
        else:
            data = yaml.load(raw, Loader=_YamlLoader)
        if not isinstance(data, dict):
            raise ValueError("Ожидается словарь полей")
        _check_strings(data, path)
        return data
    except (yaml.YAMLError, ValueError, OSError, RecursionError, OverflowError) as exc:
        raise LmdError(f"Не удалось прочитать {path}: {exc}") from exc


def _validate(schema: type[Model], values: dict, path: Path) -> Model:
    try:
        return schema.model_validate(values)
    except ValidationError as exc:
        problems = []
        for error in exc.errors(include_url=False, include_input=False):
            loc = error["loc"]
            name = ".".join(map(str, loc)) or schema.__name__
            msg = error["msg"]
            etype = error.get("type", "")
            last = str(loc[-1]) if loc else ""
            if etype == "string_type" and last in ("color_hex", "background_hex", "border_color_hex"):
                msg += " (возьмите hex-цвет в кавычки, например '000000' или 'D9E2EC')"
            elif etype == "string_type" and last == "id":
                msg += " (возьмите числовой id в кавычки, например '1')"
            elif etype == "extra_forbidden" and last == "formatting":
                msg += " (поле formatting удалено в lmd 0.5.0; используйте гибридный word_layout: true или чистый layout.yaml)"
            problems.append(f"{name}: {msg}")
        raise LmdError(f"{path}: " + "\n".join(problems)) from exc


def _layout(root: Path, name: str, archived: bool) -> tuple[Layout, bool]:
    # Collect the chain first. Merge raw fields before applying Pydantic defaults.
    parent = root
    chain: dict[Path, dict] = {}
    external = False
    while True:
        if name in _PRESETS:
            path = _PRESET
        else:
            absolute = bool(PureWindowsPath(name).anchor or Path(name).anchor)
            if archived and absolute:
                raise LmdError(f"Внешний layout в архиве запрещён: {name}")
            path = (parent / name).resolve()
            external |= absolute or not path.is_relative_to(root)
            if archived and external:
                raise LmdError(f"Путь layout/extends выходит за пределы архива: {name}")
        if path in chain:
            cycle = " -> ".join(p.name for p in [*chain, path])
            raise LmdError(f"Цикл extends: {cycle}")
        values = _read(path)
        if type(values.get("schema_version")) is not int or values["schema_version"] != 1:
            raise LmdError(f"{path}: ожидается schema_version: 1")
        chain[path] = values
        if "extends" not in values:
            break
        name = values.pop("extends")
        if not isinstance(name, str) or not name.strip():
            raise LmdError(f"{path}: extends должен быть путём или именем пресета")
        parent = path.parent

    merged = {}
    for values in reversed(chain.values()):
        merged = deep_merge(merged, values)
    return _validate(Layout, merged, next(iter(chain))), external


def _source(root: Path, source: str, folder: str, suffixes: tuple[str, ...]) -> Path:
    relative = Path(source)
    if relative.anchor or PureWindowsPath(source).anchor or ".." in relative.parts:
        raise LmdError(f"Требуется относительный путь в {folder}/: {source}")
    path = (root / relative).resolve()
    if not path.is_relative_to(root / folder):
        raise LmdError(f"Файл должен находиться в {folder}/: {source}")
    if path.suffix.lower() not in suffixes:
        raise LmdError(f"Для {source} допустимы расширения {', '.join(suffixes)}")
    if not path.is_file():
        raise LmdError(f"Файл не найден: {source}")
    return path


def _image(path: Path) -> bytes:
    data = path.read_bytes()
    try:
        image = Image.from_blob(data)
        expected = "image/png" if path.suffix.lower() == ".png" else "image/jpeg"
        if image.content_type != expected or min(image.width, image.height) <= 0:
            raise ValueError("Неверный формат или размеры")
    except (InvalidImageStreamError, UnexpectedEndOfFileError, UnrecognizedImageError,
            StructError, ValueError, IndexError, KeyError, ZeroDivisionError) as exc:
        raise LmdError(f"Повреждённое или неподдерживаемое изображение: {path.name}") from exc
    return data


def _load_inputs(project: Project, root: Path) -> None:
    errors = []
    default = project.manifest.default_page_layout
    if default not in project.layout.page_layouts:
        errors.append(f"Неизвестный default_page_layout: {default!r}")
    for cell in project.manifest.cells:
        if cell.page_layout and cell.page_layout not in project.layout.page_layouts:
            errors.append(f"{cell.id}: неизвестный page_layout {cell.page_layout!r}")
        if cell.role and cell.role not in project.layout.block_rules:
            errors.append(f"{cell.id}: неизвестная роль role {cell.role!r}")
        try:
            if isinstance(cell, TextCell):
                for role in cell.block_roles:
                    if role and role not in project.layout.block_rules:
                        errors.append(f"{cell.id}: неизвестная роль в block_roles {role!r}")
                if ref := cell.numbering:
                    levels = project.layout.numbering.get(ref.id, [])
                    if ref.level > len(levels):
                        errors.append(f"{cell.id}: не найден уровень {ref.level} в numbering {ref.id!r}")
                if cell.source:
                    path = _source(root, cell.source, "cells", (".md",))
                    text = path.read_text(encoding="utf-8-sig")
                    _check_strings(text, path)
                else:
                    text = cell.content or ""
                project.texts[cell.id] = text
                project.markdown[cell.id] = parse_markdown(text, math=project.manifest.math)
                for node in project.markdown[cell.id].walk():
                    if node.type in MATH_TYPES:
                        project.equations.register(root, node.content)
                if cell.numbering or cell.bookmarks:
                    nodes = project.markdown[cell.id].children
                    if cell.content != "" and (not nodes or nodes[0].type == "table"):
                        errors.append(f"{cell.id}: для numbering и bookmarks нужен первый абзац")
            elif isinstance(cell, FormulaCell):
                if cell.source:
                    path = _source(root, cell.source, "cells", (".tex", ".latex"))
                    latex = path.read_text(encoding="utf-8-sig").strip()
                    _check_strings(latex, path)
                else:
                    if cell.latex is None:
                        raise LmdError("Отсутствует выражение latex")
                    latex = cell.latex
                project.equations.register(root, latex)
                project.texts[cell.id] = latex
            elif isinstance(cell, TableCell):
                if cell.source:
                    path = _source(root, cell.source, "cells", (".yaml", ".yml", ".json"))
                    project.tables[cell.id] = _validate(TableData, _read(path), path)
                else:
                    if cell.data is None:
                        raise LmdError("Отсутствуют данные таблицы")
                    project.tables[cell.id] = cell.data
                for row, col, entry in project.tables[cell.id].placements():
                    if project.manifest.math and isinstance(entry.text, str) and "$" in entry.text:
                        try:
                            parts = split_math(entry.text)
                            project.table_parts[entry.text] = parts
                            for kind, source in parts:
                                if kind in MATH_TYPES:
                                    project.equations.register(root, source)
                        except LmdError as exc:
                            errors.append(f"{cell.id}: строка {row + 1}, столбец {col + 1}. {exc}")
                    if entry.role is not None and entry.role not in project.layout.block_rules:
                        errors.append(
                            f"{cell.id}: неизвестная роль role {entry.role!r} "
                            f"в строке {row + 1}, столбце {col + 1}"
                        )
            elif isinstance(cell, ImageCell):
                path = _source(root, cell.source, "assets", (".png", ".jpg", ".jpeg"))
                project.images[cell.id] = _image(path)
        except (LmdError, OSError, UnicodeError) as exc:
            errors.append(f"{cell.id}: {exc}")
    if errors:
        raise LmdError("\n".join(errors))


def _legacy_word_import(manifest: Manifest) -> bool:
    """Recognize v0.3.0 exports, whose authors never opted into dollar math."""
    if "math" in manifest.model_fields_set:
        return False
    if manifest.word_layout:
        return True
    # Portable imports before 0.3.1 had no format marker. Match the complete
    # generated naming scheme, never a single file name or user-specific path.
    required = {"meta", "layout", "default_page_layout"}
    if not required.issubset(manifest.model_fields_set) or manifest.layout != "./layout.yaml":
        return False
    for index, cell in enumerate(manifest.cells, 1):
        if isinstance(cell, FormulaCell) or cell.id != f"{cell.type}_{index:03}":
            return False
        if isinstance(cell, TextCell) and cell.content != "" and cell.source != f"cells/{index:03}_text.md":
            return False
        if isinstance(cell, TableCell) and cell.source != f"cells/{index:03}_table.yaml":
            return False
    return bool(manifest.cells)


def load_project(path: Path | str) -> Project:
    """Read a project directory or .lmd archive, validating metadata and all sources."""
    archived = not Path(path).is_dir()
    with open_project(path) as folder:
        return _load_folder(folder.resolve(), archived=archived)


def _load_folder(root: Path, *, archived: bool) -> Project:
    file = root / "manifest.yaml"
    manifest = _validate(Manifest, _read(file), file)
    if _legacy_word_import(manifest):
        manifest.math = False
    layout, external = _layout(root, manifest.layout, archived)
    project = Project(manifest, layout, external)
    _load_inputs(project, root)
    if manifest.word_layout:
        from ..word_layout import WordLayout

        project.word_layout = WordLayout.read(root)
        # Lightweight validation avoids rendering the full Document twice on build.
        project.word_layout.validate(project)
    return project
