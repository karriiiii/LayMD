"""End-to-end DOCX import tests using only synthetic documents."""

from base64 import b64decode
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile

import pytest
from docx import Document
from docx.shared import Cm
from typer.testing import CliRunner

import lmd
from lmd.cli import app

runner = CliRunner()
PNG = b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII="
)


def _run(*args, status=0):
    result = runner.invoke(app, [str(arg) for arg in args])
    assert result.exit_code == status, (result.output, result.exception)
    if status:
        assert "Ошибка" in result.output and "Traceback" not in result.output
    return result.output


@pytest.fixture
def source(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    path = Path("Исходники") / "Мой отчёт.docx"
    path.parent.mkdir()
    document = Document()
    document.core_properties.title = "Годовой отчёт"
    document.core_properties.author = "Редактор"
    document.add_heading("Введение", level=1)
    document.add_paragraph("Первоначальный текст")
    document.add_picture(BytesIO(PNG), width=Cm(2))
    table = document.add_table(rows=2, cols=2)
    table.cell(0, 0).merge(table.cell(0, 1)).text = "Итого"
    table.cell(1, 0).text = "Книги"
    table.cell(1, 1).text = "42"
    document.save(path)
    return path


@pytest.mark.parametrize("api", [False, True], ids=["cli", "api"])
@pytest.mark.parametrize("mode", ["folder", "default", "archive"])
def test_standalone_project_and_editable_markdown(source, api, mode):
    original = source.read_bytes()
    target = {
        "folder": Path("Папка проекта"),
        "default": source.with_suffix(".lmd"),
        "archive": Path("Документы") / "новый проект.lmd",
    }[mode]
    if api:
        result = lmd.import_docx(source) if mode == "default" else lmd.import_docx(source, target)
        assert result == target
    else:
        args = {"folder": [target], "default": [], "archive": ["-o", target]}[mode]
        _run("import-docx", source, *args)
    assert source.read_bytes() == original
    if mode != "default":
        assert not source.with_suffix(".lmd").exists()

    # The project must remain usable after all originals have moved away.
    source.rename("unrelated.backup")
    _run("validate", target)
    snapshot = lmd.load_project(target)
    assert snapshot.manifest.meta.title == "Годовой отчёт"
    assert snapshot.manifest.meta.author == "Редактор"
    assert list(snapshot.images.values()) == [PNG]
    assert len(snapshot.tables) == 1
    if mode == "folder":
        folder = target
    else:
        with ZipFile(target) as archive:
            assert {"manifest.yaml", "layout.yaml"} <= set(archive.namelist())
            assert not any(name.endswith(".docx") for name in archive.namelist())
            assert "import-warnings.txt" not in archive.namelist()
        assert len(Document(lmd.build(target, "from_archive.docx")).inline_shapes) == 1
        folder = lmd.unpack(target, "распакованный")
    assert not (folder / "import-warnings.txt").exists()
    markdown = next(
        path for path in (folder / "cells").glob("*.md")
        if "Первоначальный текст" in path.read_text(encoding="utf-8")
    )
    text = markdown.read_text(encoding="utf-8")
    markdown.write_text(text.replace("Первоначальный", "**Исправленный**"), encoding="utf-8")
    _run("build", folder, "-o", "после редактирования.docx")
    result = Document("после редактирования.docx")
    assert result.paragraphs[0].text == "Введение"
    paragraph = next(p for p in result.paragraphs if p.text == "Исправленный текст")
    assert any(run.bold and run.text == "Исправленный" for run in paragraph.runs)
    assert len(result.inline_shapes) == 1 and result.inline_shapes[0].width == Cm(2)
    table, = result.tables
    assert table.cell(0, 1).text == "Итого" and table.cell(1, 1).text == "42"


def test_import_warnings_are_reported_in_both_interfaces(source):
    document = Document(source)
    document.sections[0].different_first_page_header_footer = True
    document.add_section().different_first_page_header_footer = True
    document.save(source)
    notes = []
    folder = Path("existing_empty")
    folder.mkdir()
    result = lmd.import_docx(source, folder, warnings=notes)
    assert result == folder and notes
    assert len(set(notes)) == len(notes)
    name = "import-warnings.txt"
    assert (folder / name).read_text(encoding="utf-8").splitlines() == notes
    output = _run("import-docx", source)
    assert "Предупреждение" in output
    with ZipFile(source.with_suffix(".lmd")) as archive:
        assert archive.read(name).decode("utf-8").splitlines() == notes
    for note in notes:
        assert " ".join(note.split()) in " ".join(output.split())


@pytest.mark.parametrize("mode", ["folder", "archive", "same_file"])
def test_reject_overwrite_preserves_existing_data(source, mode):
    if mode == "folder":
        target = Path("existing")
        target.mkdir()
        existing = target / "notes.md"
        existing.write_bytes(b"unrelated")
    else:
        target = existing = source if mode == "same_file" else source.with_suffix(".lmd")
        if mode == "archive":
            target.write_bytes(b"previous archive")
    before = existing.read_bytes()
    _run("import-docx", source, target, status=1)
    with pytest.raises(lmd.LmdError):
        lmd.import_docx(source, target)
    assert existing.read_bytes() == before
    if mode == "folder":
        assert list(target.iterdir()) == [existing]


@pytest.mark.parametrize("case", ["missing", "not_zip", "not_docx", "extension"])
def test_bad_input_leaves_no_project(source, case):
    if case == "missing":
        source = Path("missing.docx")
    elif case == "not_zip":
        source.write_bytes(b"this is not a zip")
    elif case == "not_docx":
        with ZipFile(source, "w") as archive:
            archive.writestr("data.txt", "unrelated")
    else:
        source = source.rename("wrong_extension.doc")
    _run("import-docx", source, status=1)
    assert not source.with_suffix(".lmd").exists()
    with pytest.raises(lmd.LmdError):
        lmd.import_docx(source, "folder")
    assert not Path("folder").exists()


def test_conflicting_destinations_do_not_publish(source):
    _run("import-docx", source, "a", "-o", "b.lmd", status=1)
    assert not Path("a").exists() and not Path("b.lmd").exists()


def test_default_build_after_import_does_not_overwrite_word_source(source, monkeypatch):
    monkeypatch.chdir(source.parent)
    original = Path(source.name)
    before = original.read_bytes()
    archive = original.with_suffix(".lmd")
    _run("import-docx", original)
    _run("build", archive)
    first = Path(f"{original.stem}_rebuilt.docx")
    assert Document(first).paragraphs[0].text == "Введение"
    first.write_bytes(b"independent edits")
    _run("build", archive)
    assert first.read_bytes() == b"independent edits"
    assert Path(f"{original.stem}_rebuilt_2.docx").exists()
    assert original.read_bytes() == before
    _run("build", archive, "-o", "new.docx")
    assert Document("new.docx").paragraphs[0].text == "Введение"


def test_simplify_styles_and_compact_flags(tmp_path):
    from docx.shared import Pt

    src = tmp_path / "noisy.docx"
    doc = Document()
    p1 = doc.add_paragraph("Короткий абзац один.")
    p1.paragraph_format.space_before = Pt(0.15)
    doc.add_table(1, 1).cell(0, 0).text = "X"
    p2 = doc.add_paragraph("Короткий абзац два.")
    p2.paragraph_format.space_before = Pt(0.30)
    doc.save(src)

    raw_proj = lmd.load_project(lmd.import_docx(src, tmp_path / "raw"))
    opt_dir = tmp_path / "opt"
    _run("import-docx", src, "-o", opt_dir, "--simplify-styles", "--compact")
    opt_proj = lmd.load_project(opt_dir)
    # Jittered 0.15pt vs 0.30pt collapses cleanly under --simplify-styles!
    assert len(opt_proj.layout.block_rules) < len(raw_proj.layout.block_rules)
    # Short single-line prose is inlined directly in manifest.yaml under --compact!
    assert not list((opt_dir / "cells").glob("*.md"))
    rebuilt = Document(lmd.build(opt_dir, tmp_path / "opt.docx"))
    assert [p.text for p in rebuilt.paragraphs] == ["Короткий абзац один.", "Короткий абзац два."]


def test_simplify_styles_preserves_space_tab_stops_and_deduplicates(tmp_path):
    from docx.enum.text import WD_TAB_ALIGNMENT, WD_TAB_LEADER
    from docx.shared import Cm

    src = tmp_path / "tabs.docx"
    doc = Document()
    p = doc.add_paragraph("Формула\t(1)")
    p.paragraph_format.tab_stops.add_tab_stop(Cm(14.92), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.SPACES)
    p.paragraph_format.tab_stops.add_tab_stop(Cm(15.05), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.SPACES)
    doc.save(src)

    opt_dir = tmp_path / "opt_tabs"
    _run("import-docx", src, "-o", opt_dir, "--simplify-styles")
    opt_proj = lmd.load_project(opt_dir)
    tab_rules = [r.tab_stops for r in opt_proj.layout.block_rules.values() if r.tab_stops]
    assert len(tab_rules) == 1
    body_tabs = tab_rules[0]
    assert len(body_tabs) == 1
    assert body_tabs[0].position_cm == 15.0
    assert body_tabs[0].align == "right"
    assert body_tabs[0].leader == "spaces"
