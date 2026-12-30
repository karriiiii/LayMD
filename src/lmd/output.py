"""Commit finished files without carrying over a temporary directory's Windows ACL."""

import shutil
import stat
from collections.abc import Iterator
from contextlib import contextmanager
from pathlib import Path
from tempfile import NamedTemporaryFile
from typing import BinaryIO
from uuid import uuid4

from .errors import LmdError


@contextmanager
def atomic_output(output: Path) -> Iterator[BinaryIO]:
    """Create the file directly in the target directory so it inherits its permissions."""
    output.parent.mkdir(parents=True, exist_ok=True)
    stream = NamedTemporaryFile(dir=output.parent, prefix=".lmd-", suffix=".tmp", delete=False)
    temporary = Path(stream.name)
    try:
        with stream:
            yield stream
        # Windows requires the temporary file to be closed before the rename.
        temporary.replace(output)
    except BaseException:
        temporary.unlink(missing_ok=True)
        raise


def is_link(path: Path) -> bool:
    """A directory junction can also leave the project tree on Windows."""
    attrs = getattr(path.lstat(), "st_file_attributes", 0)
    return path.is_symlink() or bool(attrs & getattr(stat, "FILE_ATTRIBUTE_REPARSE_POINT", 0))


@contextmanager
def project_directory(destination: Path) -> Iterator[Path]:
    """Stage a project for import or unpack, inheriting the destination's ACL."""
    existed = destination.exists()
    if existed and (is_link(destination) or not destination.is_dir() or any(destination.iterdir())):
        raise LmdError(f"Для проекта нужна новая или пустая папка: {destination}")
    destination.parent.mkdir(parents=True, exist_ok=True)
    # On Windows TemporaryDirectory has a private ACL that survives a rename.
    parent = destination if existed else destination.parent
    staging = parent / f".lmd-{uuid4().hex}"
    staging.mkdir()
    try:
        yield staging
        if existed:
            if any(entry != staging for entry in destination.iterdir()):
                raise LmdError(f"В папке появились файлы: {destination}")
            for item in staging.iterdir():
                item.rename(destination / item.name)
        else:
            staging.rename(destination)
    finally:
        if staging.exists():
            shutil.rmtree(staging)
