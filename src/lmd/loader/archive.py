"""Round-trip project trees and ZIP archives without trusting ZIP member paths."""

from __future__ import annotations

import shutil
import stat
import zlib
from collections.abc import Iterator
from contextlib import contextmanager
from pathlib import Path
from tempfile import TemporaryDirectory
from typing import TYPE_CHECKING
from unicodedata import normalize
from zipfile import ZIP_DEFLATED, BadZipFile, ZipFile

import yaml

from ..errors import LmdError
from ..output import atomic_output, is_link, project_directory

if TYPE_CHECKING:
    from .resolver import Project

_IGNORED = {
    ".git", ".venv", "venv", "__pycache__", ".pytest_cache", ".ruff_cache",
    ".mypy_cache", ".coverage", ".DS_Store", "Thumbs.db",
}
_DEVICES = {"CON", "PRN", "AUX", "NUL", "CONIN$", "CONOUT$"} | {
    prefix + number for prefix in ("COM", "LPT") for number in "123456789¹²³"
}


def _unsafe_part(part: str) -> bool:
    # Reject names that Windows silently maps to a different file or device.
    return (
        not part or part.endswith((".", " "))
        or any(c in '<>:"\\|?*' or ord(c) < 32 for c in part)
        or part.partition(".")[0].rstrip().upper() in _DEVICES
    )


def _check_members(archive: ZipFile) -> None:
    seen: set[str] = set()
    nodes: dict[str, tuple[str, bool]] = {}
    for info in archive.infolist():
        name = info.orig_filename
        parts = name.removesuffix("/").split("/")
        if name != info.filename or any(_unsafe_part(p) for p in parts):
            raise LmdError(f"Недопустимый путь в архиве: {name!r}")
        mode = stat.S_IFMT(info.external_attr >> 16)
        if mode and mode != (stat.S_IFDIR if info.is_dir() else stat.S_IFREG):
            raise LmdError(f"Ссылки и специальные файлы в архиве запрещены: {name}")
        if name in seen:
            raise LmdError(f"Повторяющийся путь в архиве: {name}")
        seen.add(name)
        # Parent directories may be implicit or listed after their children.
        for end in range(1, len(parts) + 1):
            path = "/".join(parts[:end])
            key = normalize("NFC", path).casefold()
            node = (path, end < len(parts) or info.is_dir())
            if nodes.setdefault(key, node) != node:
                raise LmdError(f"Конфликт путей в архиве: {name}")
    if "manifest.yaml" not in seen:
        raise LmdError("В корне архива отсутствует manifest.yaml")


def _extract(archive: Path, root: Path) -> None:
    try:
        with ZipFile(archive) as source:
            _check_members(source)
            for info in source.infolist():
                target = root / info.filename
                if info.is_dir():
                    target.mkdir(parents=True, exist_ok=True)
                else:
                    target.parent.mkdir(parents=True, exist_ok=True)
                    with source.open(info) as reader, target.open("xb") as writer:
                        shutil.copyfileobj(reader, writer)
    except (BadZipFile, OSError, RuntimeError, EOFError, UnicodeError, zlib.error) as exc:
        raise LmdError(f"Не удалось распаковать {archive}: {exc}") from exc


@contextmanager
def open_project(path: Path | str) -> Iterator[Path]:
    """Expose a directory for the duration of loading, cleaning up extracted files."""
    path = Path(path)
    if path.is_dir():
        yield path
    else:
        with TemporaryDirectory(prefix="lmd-") as work:
            root = Path(work)
            _extract(path, root)
            yield root


def _entries(folder: Path) -> Iterator[Path]:
    for entry in sorted(folder.iterdir()):
        if entry.name in _IGNORED:
            continue
        if is_link(entry) or not (entry.is_file() or entry.is_dir()):
            raise LmdError(f"Нельзя упаковать ссылку или специальный файл: {entry}")
        if entry.is_file() and entry.suffix.lower() in {".pyc", ".docx", ".lmd"}:
            continue
        yield entry
        if entry.is_dir():
            yield from _entries(entry)


def _portable_rules(root: Path, project: Project) -> dict[str, str]:
    """Snapshot external styles. Keep unrelated local layouts intact."""
    if not project.external_layout:
        return {}
    source = (root / project.manifest.layout).resolve()
    name = "layout.yaml"
    index = 0
    while (root / name).exists() and (root / name) != source:
        index += 1
        name = f"layout-{index}.yaml"
    layout = project.layout.model_dump(mode="json", exclude_none=True)
    result = {name: yaml.safe_dump(layout, allow_unicode=True, sort_keys=False)}
    if Path(project.manifest.layout) != Path(name):
        manifest = project.manifest.model_dump(mode="json", exclude_unset=True)
        manifest["layout"] = name
        result["manifest.yaml"] = yaml.safe_dump(manifest, allow_unicode=True, sort_keys=False)
    return result


def pack(project: Path | str, output: Path | str) -> Path:
    """Validate first, then replace the output only after the ZIP is complete."""
    from .resolver import load_project

    root = Path(project).resolve()
    output = Path(output)
    if not root.is_dir():
        raise LmdError(f"Ожидалась папка проекта: {root}")
    if output.suffix.lower() != ".lmd":
        raise LmdError("Архив должен иметь расширение .lmd")
    loaded = load_project(root)
    try:
        overrides = _portable_rules(root, loaded)
        entries = list(_entries(root))
        with atomic_output(output) as temporary:
            with ZipFile(temporary, "w", ZIP_DEFLATED, strict_timestamps=False) as archive:
                for path in entries:
                    name = path.relative_to(root).as_posix()
                    if name not in overrides:
                        archive.write(path, name)
                for name, content in overrides.items():
                    archive.writestr(name, content)
            # ZipFile.write normalizes native separators when serializing the ZIP.
            temporary.seek(0)
            with ZipFile(temporary) as archive:
                _check_members(archive)
    except (OSError, BadZipFile) as exc:
        raise LmdError(f"Не удалось создать {output}: {exc}") from exc
    return output


def unpack(archive: Path | str, destination: Path | str) -> Path:
    """Extract into a new or empty directory only after reading the whole ZIP."""
    destination = Path(destination)
    try:
        with project_directory(destination) as staging:
            _extract(Path(archive), staging)
    except OSError as exc:
        raise LmdError(f"Ошибка распаковки в {destination}: {exc}") from exc
    return destination
