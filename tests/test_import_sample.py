"""Exercise the public import and build APIs with complete Word documents."""

from pathlib import Path
from zipfile import ZipFile

import pytest
from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Mm

import lmd

SAMPLE = Path(__file__).resolve().parents[1] / "examples" / "sample_report"
IMAGE = SAMPLE / "assets" / "loans.png"


def test_sample_report_via_word_and_lmd_archive(tmp_path):
    original = lmd.build(SAMPLE, tmp_path / "original.docx")
    notes = []
    archive = lmd.import_docx(original, tmp_path / "converted.lmd", warnings=notes)
    assert not notes
    project = lmd.load_project(archive)
    image, table = [c for c in project.manifest.cells if c.type in ("image", "table")]
    assert image.caption == "Выдача книг по месяцам"
    assert table.caption == "Движение фонда и выдача книг по отделам за I квартал 2026 года"
    assert table.repeat_header and len(project.tables[table.id].headers) == 2
    with ZipFile(archive) as packed:
        assert packed.read(image.source) == IMAGE.read_bytes()

    before = Document(original)
    result = lmd.build(archive, tmp_path / "rebuilt.docx")
    after = Document(result)
    with ZipFile(result) as package:
        media = [name for name in package.namelist() if name.startswith("word/media/")]
        assert [package.read(name) for name in media] == [IMAGE.read_bytes()]
    for prop in ("title", "author", "created"):
        assert getattr(after.core_properties, prop) == getattr(before.core_properties, prop)
    assert [p.text for p in after.paragraphs] == [p.text for p in before.paragraphs]
    assert len(after.sections) == 2
    for old, new in zip(before.sections, after.sections, strict=True):
        for prop in ("page_width", "page_height", "orientation", "left_margin", "right_margin",
                     "top_margin", "bottom_margin"):
            assert getattr(new, prop) == getattr(old, prop)
    assert after.sections[0].footer._element.xpath(".//w:instrText/text()") == [" PAGE "]
    assert after.sections[1].header._element.xpath(".//w:instrText/text()") == [" PAGE "]
    old_shape, = before.inline_shapes
    new_shape, = after.inline_shapes
    assert (new_shape.width, new_shape.height) == (old_shape.width, old_shape.height)
    old_table, = before.tables
    new_table, = after.tables
    assert [c.width for c in new_table.columns] == [c.width for c in old_table.columns]
    for row, expected in zip(new_table.rows, old_table.rows, strict=True):
        assert [c.text for c in row.cells] == [c.text for c in expected.cells]
    for path in (".//w:tcW/@w:w", ".//w:gridSpan/@w:val", ".//w:vMerge/@w:val",
                 ".//w:tblHeader/@w:val"):
        assert new_table._tbl.xpath(path) == old_table._tbl.xpath(path)


def test_inline_repeated_image_keeps_order_size_and_alt_text(tmp_path):
    document = Document()
    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    run = paragraph.add_run("Начало")
    for width, field, description, following in [
        (3, "descr", "Миниатюра", "Середина"), (7, "title", "График", "Конец")
    ]:
        picture = run.add_picture(str(IMAGE), width=Cm(width))
        picture._inline.docPr.set(field, description)
        run.add_text(following)
    source = tmp_path / "inline.docx"
    document.save(source)
    warnings = []
    root = lmd.import_docx(source, tmp_path / "mixed", warnings=warnings)
    assert any("внутри абзацев" in message for message in warnings)
    assert (root / "import-warnings.txt").read_text(encoding="utf-8").splitlines() == warnings
    project = lmd.load_project(root)
    assert [c.type for c in project.manifest.cells] == ["text", "image", "text", "image", "text"]
    _, first, _, second, _ = project.manifest.cells
    assert first.source == second.source
    assert (root / first.source).read_bytes() == IMAGE.read_bytes()
    assert (first.width_cm, second.width_cm) == (3, 7)
    assert (first.alt_text, second.alt_text) == ("Миниатюра", "График")
    after = Document(lmd.build(root, tmp_path / "rebuilt.docx"))
    assert [p.text for p in after.paragraphs] == ["Начало", "", "Середина", "", "Конец"]
    assert [s.width.cm for s in after.inline_shapes] == pytest.approx([3, 7])
    assert after.element.xpath(".//wp:docPr/@descr") == ["Миниатюра", "График"]
    for p in after.paragraphs[1::2]:
        assert p.alignment == WD_ALIGN_PARAGRAPH.RIGHT
        assert p._p.xpath(".//w:drawing")


def test_column_break_and_empty_middle_section(tmp_path):
    doc = Document()
    cols = doc.sections[0]._sectPr.find(qn("w:cols"))
    cols.set(qn("w:num"), "2")
    cols.set(qn("w:space"), str(Mm(6).twips))
    run = doc.add_paragraph().add_run("Слева")
    run.add_break(WD_BREAK.COLUMN)
    run.add_text("Справа")
    blank = doc.add_section(WD_SECTION.NEW_PAGE)
    blank.page_width = Mm(210)
    blank.page_height = Mm(297)
    blank._sectPr.find(qn("w:cols")).set(qn("w:num"), "1")
    doc.add_section(WD_SECTION.ODD_PAGE)
    doc.add_paragraph("Приложение")
    source = tmp_path / "columns.docx"
    doc.save(source)

    root = lmd.import_docx(source, tmp_path / "columns")
    project = lmd.load_project(root)
    assert len(project.layout.page_layouts) == 3
    breaks = [c.kind for c in project.manifest.cells if c.type == "page_break"]
    assert breaks == ["column"]
    after = Document(lmd.build(root, tmp_path / "columns_rebuilt.docx"))
    first, empty, last = after.sections
    assert first._sectPr.xpath("w:cols/@w:num") == ["2"]
    assert first._sectPr.xpath("w:cols/@w:space") == [str(Mm(6).twips)]
    assert empty.start_type == WD_SECTION.NEW_PAGE
    assert (empty.page_width.twips, empty.page_height.twips) == (Mm(210).twips, Mm(297).twips)
    assert last.start_type == WD_SECTION.ODD_PAGE
    assert after.element.xpath(".//w:br/@w:type") == ["column"]
    events = after.element.xpath(".//w:t | .//w:br | .//w:pPr/w:sectPr")
    assert [element.text or element.get(qn("w:type"), "section") for element in events] == [
        "Слева", "column", "Справа", "section", "section", "Приложение"
    ]


def test_explicit_column_break_updates_usable_image_width(tmp_path):
    doc = Document()
    cols = doc.sections[0]._sectPr.find(qn("w:cols"))
    cols.set(qn("w:equalWidth"), "0")
    cols.set(qn("w:num"), "2")
    for width in [2400, 5920]:
        col = OxmlElement("w:col")
        col.set(qn("w:w"), str(width))
        col.set(qn("w:space"), "320" if width == 2400 else "0")
        cols.append(col)
    doc.add_picture(str(IMAGE), width=Cm(4))
    doc.add_paragraph().add_run().add_break(WD_BREAK.COLUMN)
    doc.add_picture(str(IMAGE), width=Cm(9))
    source = tmp_path / "unequal.docx"
    doc.save(source)
    archive = lmd.import_docx(source)
    after = Document(lmd.build(archive, tmp_path / "unequal_rebuilt.docx"))
    assert [shape.width.cm for shape in after.inline_shapes] == pytest.approx([4, 9])
    assert after.sections[0]._sectPr.xpath("w:cols/w:col/@w:w") == ["2400", "5920"]
