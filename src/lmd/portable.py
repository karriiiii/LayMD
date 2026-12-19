"""Convert a preserved Word import to a clean, pure LMD project without word-layout/."""

import shutil
from pathlib import Path
from tempfile import TemporaryDirectory

import yaml

from .errors import LmdError
from .loader.archive import _entries, _portable_rules, open_project, pack
from .loader.resolver import _load_folder, load_project
from .output import project_directory


def _convert(source: Path, output: Path) -> list[str]:
    with open_project(source) as folder:
        root = folder.resolve()
        project = _load_folder(root, archived=not source.is_dir())
        if not project.manifest.word_layout:
            raise LmdError("Проект уже переносимый. Для преобразования нужен импорт с --preserve-word.")
        manifest = project.manifest.model_dump(mode="json", exclude_unset=True, exclude={"word_layout"})
        manifest["math"] = project.manifest.math
        overrides = _portable_rules(root, project)
        overrides.pop("manifest.yaml", None)
        for path in _entries(root):
            relative = path.relative_to(root)
            if relative.parts[0].casefold() in {"word-layout", "manifest.yaml", "import-warnings.txt"}:
                continue
            destination = output / relative
            if path.is_dir():
                destination.mkdir()
            else:
                shutil.copyfile(path, destination)
        for name, content in overrides.items():
            (output / name).write_text(content, encoding="utf-8", newline="\n")
            manifest["layout"] = name
        (output / "manifest.yaml").write_text(
            yaml.safe_dump(manifest, allow_unicode=True, sort_keys=False), encoding="utf-8", newline="\n"
        )
    return []


def make_portable(
    source: str | Path,
    destination: str | Path | None = None,
    *,
    warnings: list[str] | None = None,
) -> Path:
    """Publish a clean LMD archive or directory without word-layout/, leaving input untouched."""
    source = Path(source)
    if destination is None:
        base = source if source.name and source.name != ".." else source.resolve()
        stem = base.name if base.is_dir() else base.stem
        target = base.with_name(stem + "_portable.lmd")
    else:
        target = Path(destination)
    if target.resolve().is_relative_to(source.resolve()):
        raise LmdError("Укажите путь вне исходного проекта.")
    if target.suffix.lower() == ".docx":
        raise LmdError("Укажите папку или архив .lmd для переносимого проекта.")
    try:
        if target.suffix.lower() == ".lmd":
            if target.exists() or target.is_symlink():
                raise LmdError(f"Архив уже существует: {target}. Укажите другое имя.")
            with TemporaryDirectory(prefix="lmd-portable-") as staging:
                notes = _convert(source, Path(staging))
                pack(staging, target)
        else:
            with project_directory(target) as staging:
                notes = _convert(source, staging)
                load_project(staging)
    except LmdError:
        raise
    except (OSError, ValueError, KeyError, IndexError, yaml.YAMLError) as exc:
        raise LmdError(f"Не удалось преобразовать {source.name}. {exc}") from exc
    if warnings is not None:
        warnings.extend(notes)
    return target
