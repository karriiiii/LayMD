from pathlib import Path
from shutil import copyfile
from zipfile import ZipFile

import pytest
import yaml
from docx import Document
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Mm, Pt
from lxml import etree

import lmd

SAMPLE = Path(__file__).resolve().parents[1] / "examples/sample_report"


def test_sample_report_from_directory_and_archive(tmp_path):
    folder_result = lmd.build(SAMPLE, tmp_path / "sample.docx")
    source = lmd.pack(SAMPLE, tmp_path / "packed.lmd")
    snapshot = lmd.load_project(source)
    result = lmd.build(snapshot, tmp_path / "from_archive.docx")
    with ZipFile(result) as actual, ZipFile(folder_result) as expected:
        assert actual.namelist() == expected.namelist()
        for part in expected.namelist():
            assert actual.read(part) == expected.read(part), part
            if part.endswith((".xml", ".rels")):
                etree.fromstring(actual.read(part))
        assert actual.read("word/media/image1.png") == (SAMPLE / "assets/loans.png").read_bytes()

    doc = Document(result)
    assert doc.core_properties.title == "Работа библиотеки за I квартал 2026 года"
    assert doc.core_properties.author == "Учебная библиотека"
    assert doc.core_properties.created.date().isoformat() == "2026-03-31"
    assert doc.core_properties.modified == doc.core_properties.created
    a4, a3 = doc.sections
    assert (a4.page_width.twips, a4.page_height.twips) == (11906, 16838)
    assert (a3.page_width.twips, a3.page_height.twips) == (23811, 16838)
    assert a4.orientation == WD_ORIENT.PORTRAIT and a3.orientation == WD_ORIENT.LANDSCAPE
    assert a3.start_type == WD_SECTION.NEW_PAGE
    assert a4.left_margin.mm == pytest.approx(30, abs=0.01)
    assert a4.right_margin.mm == pytest.approx(15, abs=0.01)
    for margin in [a3.top_margin, a3.bottom_margin, a3.left_margin, a3.right_margin]:
        assert margin.mm == pytest.approx(20, abs=0.01)
    image, = doc.inline_shapes
    assert image.width.mm == pytest.approx(165 * 0.92)
    table, = doc.tables
    assert sum(c.width.twips for c in table.columns) == Mm(380).twips
    assert len(table._tbl.xpath(".//w:tblHeader")) == 2
    assert table._tbl.xpath(".//w:gridSpan/@w:val") == ["4", "4", "2"]
    assert len(table._tbl.xpath('.//w:vMerge[@w:val="restart"]')) == 5
    assert table.cell(2, 0).text == table.cell(3, 0).text == "Абонемент"
    assert table.cell(8, 9).text == "6030"
    names = [p.text for p in doc.paragraphs if p.style.name == "LMD caption"]
    assert names[0] == "Рисунок 1 – Выдача книг по месяцам"
    assert names[1].startswith("Таблица 1 – Движение фонда")
    assert doc.styles["LMD caption"].font.size == Pt(12)
    assert doc.styles["LMD h1"].font.all_caps
    assert doc.styles["LMD h1"].paragraph_format.keep_with_next
    assert doc.styles["LMD body"].paragraph_format.first_line_indent.cm == pytest.approx(1.25, abs=0.001)


def _render(root, cells, **rules):
    (root / "manifest.yaml").write_text(
        yaml.safe_dump({"schema_version": 1, "cells": cells}), encoding="utf-8"
    )
    (root / "layout.yaml").write_text(
        yaml.safe_dump({"schema_version": 1, "extends": "gost_basic", **rules}), encoding="utf-8"
    )
    return Document(lmd.build(root, root / "test.docx"))


def test_first_override_numbering_and_page_breaks(tmp_path):
    def text(name, page=None):
        return {"id": name, "type": "text", "content": name, "page_layout": page}

    doc = _render(tmp_path, [
        text("cover", "front_matter"), text("continued"),
        {"id": "break", "type": "page_break"}, text("index", "front_matter"),
        {"id": "to_main", "type": "page_break", "page_layout": "default"},
        text("main"), text("more", "default"),
        {"id": "before_wide", "type": "page_break"}, text("wide", "a4_landscape"),
        text("supplement", "extra"), text("end", "front_matter"),
    ], page_layouts={
        "default": {"page_number": {"start_at": 7}},
        "a4_landscape": {"page_number": {"position": "top", "align": "right"}},
        "extra": {"size": "A3", "page_number": {"show": False}},
    })
    cover, main, wide, extra, end = doc.sections
    assert len(doc.element.xpath('.//w:br[@w:type="page"]')) == 1
    assert main._sectPr.xpath("w:pgNumType/@w:start") == ["7"]
    for section in [cover, wide, extra, end]:
        assert not section._sectPr.xpath("w:pgNumType")
    assert (wide.page_width.twips, wide.page_height.twips) == (16838, 11906)
    assert (extra.page_width.twips, extra.page_height.twips) == (16838, 23811)
    for section in doc.sections:
        assert not section.header.is_linked_to_previous
        assert not section.footer.is_linked_to_previous
    for section in [cover, extra, end]:
        for part in (section.header, section.footer):
            assert not part._element.xpath(".//w:instrText")
    assert main.footer._element.xpath(".//w:instrText/text()") == [" PAGE "]
    assert not main.header._element.xpath(".//w:instrText")
    assert wide.header._element.xpath(".//w:instrText/text()") == [" PAGE "]
    assert wide.header.paragraphs[0].alignment == WD_ALIGN_PARAGRAPH.RIGHT
    assert not wide.footer._element.xpath(".//w:instrText")


def test_images_follow_active_section_and_caption_position(tmp_path):
    (tmp_path / "assets").mkdir()
    copyfile(SAMPLE / "assets/loans.png", tmp_path / "assets/file.png")
    image = {"type": "image", "source": "assets/file.png", "align": "left"}
    doc = _render(tmp_path, [
        dict(image, id="a", width_percent=50, caption="First"),
        {"type": "text", "id": "b", "content": "Wide", "page_layout": "a3_landscape"},
        dict(image, id="c", width_percent=50),
        dict(image, id="d", width_cm=6.2, caption="Second"),
        dict(image, id="e", page_layout="default", width_cm=99),
    ], captions={"figure": {"position": "above", "template": "Fig. {index} / {title}"}})
    assert [pic.width.mm for pic in doc.inline_shapes] == pytest.approx([82.5, 187.5, 62, 165])
    captions = [p for p in doc.paragraphs if p.style.name == "LMD caption"]
    assert [p.text for p in captions] == ["Fig. 1 / First", "Fig. 2 / Second"]
    for caption in captions:
        assert caption.paragraph_format.keep_with_next
        assert caption._p.getnext().xpath(".//w:drawing")
    assert doc.paragraphs[1].alignment == WD_ALIGN_PARAGRAPH.LEFT


def test_invalid_inputs_leave_existing_output_intact(tmp_path, monkeypatch):
    output = tmp_path / "result.docx"
    output.write_bytes(b"existing")
    (tmp_path / "layout.yaml").write_bytes(b"schema_version: 1\nextends: gost\n")
    (tmp_path / "manifest.yaml").write_bytes(
        b"schema_version: 1\ncells: [{id: broken, type: image, source: assets/missing.png}]"
    )
    monkeypatch.setattr("lmd.renderer.engine.Document", lambda: pytest.fail("premature render"))
    with pytest.raises(lmd.LmdError, match="broken.*missing.png"):
        lmd.build(tmp_path, output)
    assert output.read_bytes() == b"existing"


def test_style_ids_and_inline_table(tmp_path):
    doc = _render(tmp_path, [
        {"id": "one", "type": "text", "content": "A", "role": "report title"},
        {"id": "two", "type": "text", "content": "B", "role": "reporttitle"},
        {"id": "t", "type": "table", "data": {"rows": [[1, 2], [3, 4]]}, "caption": "Test"},
    ], block_rules={"report title": {"size_pt": 22}, "reporttitle": {"size_pt": 18}},
       captions={"table": {"position": "below"}})
    first, second, caption = doc.paragraphs
    assert doc.core_properties.created is None and doc.core_properties.modified is None
    assert first.style.style_id != second.style.style_id
    assert first.style.font.size == Pt(22) and second.style.font.size == Pt(18)
    assert caption.text == "Таблица 1 – Test"
    for cell in doc.tables[0].rows[-1].cells:
        assert cell.paragraphs[0].paragraph_format.keep_with_next


def test_image_fits_height_and_preserves_proportions(tmp_path):
    (tmp_path / "assets").mkdir()
    copyfile(SAMPLE / "assets/loans.png", tmp_path / "assets/file.png")
    doc = _render(tmp_path, [{"type": "image", "id": "tall", "source": "assets/file.png"}],
                  page_layouts={"default": {"margins_mm": {"top": 130, "bottom": 130}}})
    picture, = doc.inline_shapes
    assert picture.height == Mm(37)
    assert picture.width / picture.height == pytest.approx(3.0)
