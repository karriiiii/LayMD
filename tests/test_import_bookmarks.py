"""Internal Word hyperlinks should use named bookmarks, without OPC relationships."""

import pytest
import yaml
from docx import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

import lmd
from lmd.importer.paragraphs import document_bookmarks, paragraph_bookmarks, paragraph_events
from lmd.renderer.bookmarks import add_bookmarks


def _target(paragraph, name, number=1):
    start = OxmlElement("w:bookmarkStart")
    start.set(qn("w:id"), str(number))
    start.set(qn("w:name"), name)
    paragraph._p.insert(int(paragraph._p.pPr is not None), start)
    end = OxmlElement("w:bookmarkEnd")
    end.set(qn("w:id"), str(number))
    paragraph._p.append(end)


def _link(paragraph, name, label):
    link = OxmlElement("w:hyperlink")
    link.set(qn("w:anchor"), name)
    link.append(paragraph.add_run(label)._r)
    paragraph._p.append(link)
    return link


@pytest.mark.parametrize("style", [None, "Heading 1"])
def test_bookmark_ranges_wrap_all_content_after_properties(style):
    paragraph = Document().add_paragraph("См. ", style=style)
    _link(paragraph, "first", "введение")
    before = list(paragraph._p)
    add_bookmarks(paragraph, [], 8)
    assert list(paragraph._p) == before
    add_bookmarks(paragraph, ["first", "second"], 8)
    expected = ["pPr"] if style else []
    expected.extend(["bookmarkStart", "bookmarkStart", "r", "hyperlink", "bookmarkEnd", "bookmarkEnd"])
    assert [e.tag for e in paragraph._p] == [qn(f"w:{tag}") for tag in expected]
    assert paragraph._p.xpath("w:bookmarkStart/@w:id") == ["8", "9"]
    assert paragraph._p.xpath("w:bookmarkEnd/@w:id") == ["9", "8"]
    assert paragraph_bookmarks(paragraph) == ["first", "second"]


@pytest.mark.parametrize("name", ["_Toc123", "Раздел_1", "x" * 40])
def test_forward_reference_and_optional_index(name):
    doc = Document()
    source = doc.add_paragraph("См. ")
    _link(source, name, "раздел")
    target = doc.add_paragraph("Заголовок")
    _target(target, name)
    _target(target, "_GoBack", 2)
    _target(target, name, 3)
    assert paragraph_bookmarks(target) == [name]
    assert document_bookmarks(doc) == {name}
    assert type(paragraph_bookmarks(target)[0]) is str
    assert type(next(iter(document_bookmarks(doc)))) is str
    warnings = []
    expected = [("text", f"См. [раздел](#{name})")]
    assert paragraph_events(source, warnings) == expected
    assert paragraph_events(source, warnings, document_bookmarks(doc)) == expected
    assert not warnings
    assert paragraph_events(source, warnings, set()) == [("text", "См. раздел")]
    assert warnings


@pytest.mark.parametrize("name", ["_GoBack", "bad-name", "x" * 41, "two words", "unknown"])
def test_invalid_or_missing_link_retains_visible_text(name):
    doc = Document()
    paragraph = doc.add_paragraph("См. ")
    _link(paragraph, name, "раздел")
    if name != "unknown":
        _target(doc.add_paragraph("Глава"), name)
    assert not document_bookmarks(doc)
    warnings = []
    assert paragraph_events(paragraph, warnings) == [("text", "См. раздел")]
    assert any("закладк" in note for note in warnings)


def test_external_link_with_anchor_is_still_external():
    paragraph = Document().add_paragraph()
    link = _link(paragraph, "chapter", "Материалы")
    rid = paragraph.part.relate_to("https://example.org/", RT.HYPERLINK, is_external=True)
    link.set(qn("r:id"), rid)
    warnings = []
    assert paragraph_events(paragraph, warnings) == [
        ("text", "[Материалы](https://example.org/#chapter)")
    ]
    assert not warnings


def test_link_label_is_literal_and_nested_markup_is_not_a_new_link():
    paragraph = Document().add_paragraph()
    _link(paragraph, "chapter", "Таблица [1](#other)")
    warnings = []
    assert paragraph_events(paragraph, warnings, {"chapter"}) == [
        ("text", r"[Таблица \[1\](\#other)](#chapter)")
    ]
    assert not warnings


def test_ignore_removed_text_table_cells_and_nonbody_targets():
    doc = Document()
    header = doc.sections[0].header.paragraphs[0]
    header.text = "Верхний колонтитул"
    _target(header, "header")
    cell = doc.add_table(rows=1, cols=1).cell(0, 0)
    cell.text = "Ячейка"
    _target(cell.paragraphs[0], "table")
    paragraph = doc.add_paragraph("Текст")
    _target(paragraph, "removed")
    deleted = OxmlElement("w:del")
    deleted.append(paragraph._p.find(qn("w:bookmarkStart")))
    paragraph._p.append(deleted)
    assert not paragraph_bookmarks(paragraph)
    assert not document_bookmarks(doc)


def test_docx_lmd_docx_preserves_anchors_and_mixed_label_runs(tmp_path):
    doc = Document()
    first = doc.add_paragraph("См. ")
    link = _link(first, "Раздел_1", "раздел ")
    run = first.add_run("один")
    run.bold = True
    link.append(run._r)
    first.add_run(" и ")
    _link(first, "_Toc987", "выводы")
    _target(doc.add_heading("Раздел один", 1), "Раздел_1")
    doc.add_paragraph("Обычный текст")
    last = doc.add_paragraph("Выводы")
    _target(last, "_Toc987", 2)
    _target(last, "_GoBack", 3)
    source = tmp_path / "links.docx"
    doc.save(source)

    project = lmd.import_docx(source, tmp_path / "converted")
    snapshot = lmd.load_project(project)
    markdown = "\n".join(snapshot.texts.values())
    assert "[раздел **один**](#Раздел_1)" in markdown
    assert "[выводы](#_Toc987)" in markdown
    assert [name for c in snapshot.manifest.cells for name in c.bookmarks] == [
        "Раздел_1", "_Toc987"
    ]
    rebuilt = Document(lmd.build(snapshot, tmp_path / "rebuilt.docx"))
    first = rebuilt.paragraphs[0]
    assert first.text == "См. раздел один и выводы"
    assert first._p.xpath("./w:hyperlink/@w:anchor") == ["Раздел_1", "_Toc987"]
    assert first._p.xpath("w:hyperlink[1]/w:r[w:rPr/w:b]/w:t/text()") == ["один"]
    assert not first._p.xpath("w:hyperlink/@r:id")
    assert not any(rel.reltype == RT.HYPERLINK for rel in rebuilt.part.rels.values())
    assert {p.text: paragraph_bookmarks(p) for p in rebuilt.paragraphs if paragraph_bookmarks(p)} == {
        "Раздел один": ["Раздел_1"], "Выводы": ["_Toc987"],
    }
    starts = rebuilt.element.xpath(".//w:bookmarkStart/@w:id")
    assert len(set(starts)) == len(starts) == 2
    assert rebuilt.element.xpath(".//w:bookmarkEnd/@w:id") == starts


def test_broken_link_survives_import_as_plain_text(tmp_path):
    doc = Document()
    _link(doc.add_paragraph(), "missing", "Введение")
    source = tmp_path / "missing.docx"
    doc.save(source)
    warnings = []
    result = lmd.import_docx(source, warnings=warnings)
    assert any("закладк" in note for note in warnings)
    paragraph = Document(lmd.build(result, tmp_path / "result.docx")).paragraphs[0]
    assert paragraph.text == "Введение" and not paragraph.hyperlinks


def test_hand_authored_markdown_bookmarks_and_duplicate_validation(tmp_path):
    cells = [
        {"id": "intro", "type": "text", "content": "[См. итоги](#Итоги)"},
        {"id": "last", "type": "text", "content": "## Итоги", "bookmarks": ["Итоги", "end"]},
    ]
    manifest = tmp_path / "manifest.yaml"
    manifest.write_text(yaml.safe_dump({"schema_version": 1, "cells": cells}), encoding="utf-8")
    (tmp_path / "layout.yaml").write_text("schema_version: 1\nextends: gost_basic\n", encoding="utf-8")
    document = lmd.render(lmd.load_project(tmp_path))
    first, second = document.paragraphs
    assert first._p.xpath("w:hyperlink/@w:anchor") == ["Итоги"]
    assert paragraph_bookmarks(second) == ["Итоги", "end"]
    cells[0]["bookmarks"] = ["end"]
    manifest.write_text(yaml.safe_dump({"schema_version": 1, "cells": cells}), encoding="utf-8")
    with pytest.raises(lmd.LmdError, match="end"):
        lmd.load_project(tmp_path)
