from pathlib import Path
from stat import S_IFLNK
from zipfile import ZipFile, ZipInfo

import pytest
import yaml

from lmd.errors import LmdError
from lmd.loader.archive import open_project, pack, unpack


@pytest.fixture
def project(tmp_path: Path) -> Path:
    root = tmp_path / "project"
    (root / "cells").mkdir(parents=True)
    (root / "assets").mkdir()
    (root / "cells" / "текст.md").write_text("# Текст", encoding="utf-8")
    (root / "manifest.yaml").write_text(
        "schema_version: 1\n"
        "default_page_layout: default\n"
        "cells:\n"
        "  - {id: intro, type: text, source: cells/текст.md}\n",
        encoding="utf-8",
    )
    (root / "layout.yaml").write_text(
        "schema_version: 1\nextends: presets/gost_basic.yaml\n", encoding="utf-8"
    )
    return root


def test_round_trip(project: Path, tmp_path: Path):
    from lmd import load_project

    for name in (".git", ".venv", "__pycache__", ".pytest_cache"):
        (project / name).mkdir()
        (project / name / "internal").write_bytes(b"data")
    (project / "report.docx").write_bytes(b"output")
    out = project / "report.lmd"
    assert pack(project, out) == out
    pack(project, out)
    with ZipFile(out) as archive:
        assert set(archive.namelist()) == {
            "assets/", "cells/", "cells/текст.md", "manifest.yaml", "layout.yaml"
        }
        for name in archive.namelist():
            if not name.endswith("/"):
                assert archive.read(name) == (project / name).read_bytes()
    with open_project(out) as extracted:
        assert (extracted / "assets").is_dir()
    assert not extracted.exists()
    with open_project(project) as directory:
        assert directory == project
    assert load_project(out).texts == {"intro": "# Текст"}
    destination = tmp_path / "copy"
    destination.mkdir()
    assert unpack(out, destination) == destination
    assert (destination / "assets").is_dir()
    assert load_project(destination).manifest == load_project(project).manifest


@pytest.mark.parametrize("external", ["layout", "extends"])
def test_pack_external_styles(project: Path, tmp_path: Path, external: str):
    from lmd import load_project

    base = tmp_path / "shared.yaml"
    base.write_text(
        "schema_version: 1\nextends: presets/gost_basic.yaml\n"
        "block_rules: {body: {font: Arial}}\n", encoding="utf-8"
    )
    if external == "layout":
        with (project / "manifest.yaml").open("a", encoding="utf-8") as manifest:
            manifest.write("layout: ../shared.yaml\n")
    else:
        (project / "layout.yaml").write_text(
            "schema_version: 1\nextends: ../shared.yaml\n"
            "block_rules: {body: {size_pt: 13}}\n", encoding="utf-8"
        )
    original = {p: p.read_bytes() for p in project.glob("*.yaml")}
    expected = load_project(project).layout
    out = pack(project, tmp_path / "report.lmd")
    assert all(p.read_bytes() == data for p, data in original.items())
    base.rename(tmp_path / "removed.yaml")
    actual = load_project(out)
    assert actual.layout.block_rules == expected.block_rules
    assert actual.layout.page_layouts == expected.page_layouts
    assert not actual.external_layout
    copied = unpack(out, tmp_path / "copy")
    styles = yaml.safe_load((copied / actual.manifest.layout).read_text(encoding="utf-8"))
    assert "extends" not in styles
    if external == "layout":
        assert (copied / "layout.yaml").read_bytes() == original[project / "layout.yaml"]


def test_pack_validates_before_replacing_archive(project: Path, tmp_path: Path):
    out = tmp_path / "existing.lmd"
    out.write_bytes(b"previous")
    (project / "manifest.yaml").write_bytes(b"schema_version: 345")
    with pytest.raises(LmdError):
        pack(project, out)
    assert out.read_bytes() == b"previous"


@pytest.mark.parametrize("names", [
    ["../outside"], ["/root.txt"], ["C:/absolute"], [r"cells\..\outside"],
    ["cells//file"], ["cells/./file"], ["cells/CON.txt"], ["alt:data"],
    ["Manifest.yaml"], ["cells/item", "cells/ITEM"], ["cells/item", "cells"],
    ["item", "item/file"], ["item/", "item"],
])
def test_unpack_rejects_unsafe_paths_and_collisions(tmp_path: Path, names: list[str]):
    out = tmp_path / "bad.lmd"
    with ZipFile(out, "w") as archive:
        archive.writestr("manifest.yaml", "{}")
        for name in names:
            archive.writestr(name, b"")
    with pytest.raises(LmdError):
        unpack(out, tmp_path / "copy")
    assert not (tmp_path / "copy").exists()
    assert not (tmp_path / "outside").exists()


def test_open_project_rejects_link(tmp_path: Path):
    out = tmp_path / "bad.lmd"
    with ZipFile(out, "w") as archive:
        archive.writestr("manifest.yaml", "{}")
        link = ZipInfo("assets/link")
        link.create_system = 3
        link.external_attr = (S_IFLNK | 0o777) << 16
        archive.writestr(link, "../../outside")
    with pytest.raises(LmdError), open_project(out):
        pytest.fail("unpacked a link")


def test_unpack_preserves_nonempty_directory(tmp_path: Path):
    out = tmp_path / "project.lmd"
    with ZipFile(out, "w") as archive:
        archive.writestr("manifest.yaml", "{}")
    dest = tmp_path / "copy"
    dest.mkdir()
    (dest / "manifest.yaml").write_bytes(b"existing")
    with pytest.raises(LmdError):
        unpack(out, dest)
    assert (dest / "manifest.yaml").read_bytes() == b"existing"


def test_unpack_corrupted_entry_leaves_no_partial_files(tmp_path: Path):
    out = tmp_path / "bad.lmd"
    with ZipFile(out, "w") as archive:
        archive.writestr("manifest.yaml", "{}")
        archive.writestr("cells/a.md", b"original")
    out.write_bytes(out.read_bytes().replace(b"original", b"corrupt!"))
    dest = tmp_path / "dest"
    dest.mkdir()
    with pytest.raises(LmdError):
        unpack(out, dest)
    assert list(dest.iterdir()) == []


def test_open_project_rejects_duplicate_names(tmp_path: Path):
    out = tmp_path / "bad.lmd"
    with ZipFile(out, "w") as archive:
        archive.writestr("manifest.yaml", "{}")
        with pytest.warns(UserWarning, match="Duplicate name"):
            archive.writestr("manifest.yaml", "other")
    with pytest.raises(LmdError, match="manifest.yaml"), open_project(out):
        pytest.fail("unpacked duplicate entries")


def test_unpack_requires_valid_zip_and_root_manifest(tmp_path: Path):
    out = tmp_path / "bad.lmd"
    out.write_bytes(b"not a zip")
    with pytest.raises(LmdError):
        unpack(out, tmp_path / "copy")
    with ZipFile(out, "w") as archive:
        archive.writestr("project/manifest.yaml", "{}")
    with pytest.raises(LmdError, match="manifest.yaml"):
        unpack(out, tmp_path / "copy")
