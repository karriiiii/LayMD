"""Clean template stripping, standalone archives and validation for portable LMD projects."""

from zipfile import ZipFile

import pytest
import yaml
from docx import Document
from docx.enum.text import WD_BREAK
from docx.shared import Pt

import lmd


def _write(file, data):
    file.write_text(yaml.safe_dump(data, allow_unicode=True, sort_keys=False), encoding="utf-8")


@pytest.fixture
def source(tmp_path):
    original = tmp_path / "test.docx"
    doc = Document()
    doc.add_paragraph("Отдельный текст документа").runs[0].font.size = Pt(17)
    doc.save(original)
    return lmd.import_docx(original, tmp_path / "source", preserve_word=True)


def test_archive_contains_only_portable_content_and_user_extras(source, tmp_path):
    (source / "extras").mkdir()
    (source / "extras/notes.txt").write_bytes(b"notes")
    (source / "copy.docx").write_bytes(b"old")
    old = yaml.safe_load((source / "manifest.yaml").read_bytes())
    target = lmd.make_portable(source)
    with ZipFile(target) as z:
        data = yaml.safe_load(z.read("manifest.yaml"))
        assert "word_layout" not in data
        assert "formatting" not in data
        assert data["meta"] == old["meta"] and data["cells"] == old["cells"]
        assert z.read("extras/notes.txt") == b"notes"
        assert z.read("layout.yaml") == (source / "layout.yaml").read_bytes()
        assert not any(
            n.startswith("word-layout/") or n.endswith((".docx", "document.xml", "index.json", "formatting.json"))
            for n in z.namelist()
        )
    project = lmd.load_project(target)
    target.rename(tmp_path / "moved.lmd")
    assert project.word_layout is None
    assert lmd.render(project).paragraphs[0].text == "Отдельный текст документа"


def test_external_styles_become_local_and_changes_take_precedence(source, tmp_path):
    (source / "layout.yaml").rename(tmp_path / "base.yaml")
    _write(source / "layout.yaml", {"schema_version": 1, "extends": "../base.yaml"})
    portable = lmd.make_portable(source, tmp_path / "out")
    (tmp_path / "base.yaml").rename(tmp_path / "backup.yaml")
    loaded = lmd.load_project(portable)
    assert not loaded.external_layout
    cell = loaded.manifest.cells[0]
    loaded.layout.block_rules[cell.role or "body"].size_pt = 19
    fresh = lmd.render(loaded).paragraphs[0]
    assert fresh.style.font.size == Pt(19)


def test_literal_dollars_legacy_import(source, tmp_path):
    manifest = yaml.safe_load((source / "manifest.yaml").read_bytes())
    del manifest["math"]
    _write(source / "manifest.yaml", manifest)
    (source / manifest["cells"][0]["source"]).write_text("$x$", encoding="utf-8")
    target = lmd.make_portable(source, tmp_path / "ordinary")
    data = yaml.safe_load((target / "manifest.yaml").read_bytes())
    assert data["math"] is False
    data["cells"][0]["id"] = "renamed"
    _write(target / "manifest.yaml", data)
    assert lmd.render(lmd.load_project(target)).paragraphs[0].text == "$x$"


def test_column_and_page_breaks_keep_their_place_in_preserve_word(tmp_path):
    doc = Document()
    p = doc.add_paragraph("Слева")
    p.add_run().add_break(WD_BREAK.COLUMN)
    p.add_run("Справа").bold = True
    p.add_run().add_break(WD_BREAK.PAGE)
    p.add_run("Продолжение")
    doc.save(tmp_path / "input.docx")
    src = lmd.import_docx(tmp_path / "input.docx", tmp_path / "exact", preserve_word=True)
    middle = next(f for f in (src / "cells").glob("*.md") if "Справа" in f.read_text(encoding="utf-8"))
    middle.write_text("**В правой колонке**\n", encoding="utf-8")
    result = lmd.render(lmd.load_project(src))
    paragraph, = result.paragraphs
    assert paragraph.text == "СлеваВ правой колонкеПродолжение"
    assert paragraph._p.xpath("./w:r/w:br/@w:type") == ["column", "page"]
    assert next(r for r in paragraph.runs if r.text == "В правой колонке").bold


def test_no_output_on_conversion_of_plain_or_corrupt_project(source, tmp_path):
    plain = lmd.make_portable(source, tmp_path / "ordinary")
    with pytest.raises(lmd.LmdError, match="preserve-word"):
        lmd.make_portable(plain, tmp_path / "other.lmd")
    with pytest.raises(lmd.LmdError, match="вне"):
        lmd.make_portable(source, source / "nested")
    (source / "word-layout/word/document.xml").write_bytes(b"broken")
    with pytest.raises(lmd.LmdError, match="разметки Word"):
        lmd.make_portable(source, tmp_path / "other.lmd")
    assert not (tmp_path / "other.lmd").exists()
    assert not (source / "nested").exists()
