from io import BytesIO

import pytest
from docx import Document
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Mm, Twips
from pydantic import ValidationError

import lmd
from lmd.importer.pages import read_page
from lmd.models.layout import PageLayout
from lmd.renderer.sections import configure_section


def _rendered(page):
    doc = Document()
    configure_section(doc.sections[0], page)
    stream = BytesIO()
    doc.save(stream)
    return Document(stream).sections[0]


@pytest.mark.parametrize("size,orientation,dimensions", [
    ("A4", "portrait", (210, 297)),
    ("A3", "landscape", (420, 297)),
    ("Letter", "landscape", (279.4, 215.9)),
    ("Legal", "portrait", (215.9, 355.6)),
])
def test_standard_paper(size, orientation, dimensions):
    section = _rendered(PageLayout(
        size=size, orientation=orientation,
        header_distance_mm=0, footer_distance_mm=11, gutter_mm=3,
        margins_mm={"top": 0, "left": 18, "right": 15.5, "bottom": 17},
    ))
    warnings = []
    page = read_page(section, warnings)
    assert not warnings
    assert page.size == size and page.orientation == orientation
    assert page.dimensions_mm == dimensions
    assert (section.page_width.twips, section.page_height.twips) == tuple(
        Mm(length).twips for length in dimensions
    )
    assert page.header_distance_mm == 0 and page.footer_distance_mm == 11
    assert page.gutter_mm == 3 and page.usable_width_mm == dimensions[0] - 36.5
    assert page.margins_mm.model_dump() == {"top": 0, "left": 18, "right": 15.5, "bottom": 17}


@pytest.mark.parametrize("start", list(WD_SECTION))
def test_custom_sheet_and_section_start(start):
    doc = Document()
    section = doc.add_section(start)
    section.orientation = WD_ORIENT.LANDSCAPE
    section.page_width, section.page_height = Twips(15389), Twips(9057)
    page = read_page(section, [])
    assert page.size == "custom"
    assert page.orientation == "landscape"
    assert page.start_type == start.name.lower()
    actual = _rendered(page)
    assert actual.start_type == start
    assert actual.page_width == section.page_width
    assert actual.page_height == section.page_height


@pytest.mark.parametrize("overrides", [
    {"size": "custom", "width_mm": 200},
    {"size": "custom", "height_mm": 10, "width_mm": 30},
    {"size": "A3", "width_mm": 200},
    {"header_distance_mm": -1},
    {"page_number": {"text_offset": 100}},
    {"columns": {"count": 0}},
    {"columns": {"count": 4, "gap_mm": 100}},
    {"columns": {"count": 2, "items": [{"width_mm": 40}]}},
    {"columns": {"items": [{"width_mm": -12}]}},
])
def test_invalid_page(overrides):
    with pytest.raises(ValidationError):
        PageLayout(**overrides)


def _simple_field(instruction, result):
    field = OxmlElement("w:fldSimple")
    field.set(qn("w:instr"), instruction)
    field.append(parse_xml(f'<w:r {nsdecls("w")}><w:t>{result}</w:t></w:r>'))
    return field


def test_no_mutation_when_resolving_absent_and_linked_headers():
    doc = Document()
    first = doc.sections[0]
    original = doc.element.xml
    relations = set(doc.part.rels)
    assert not read_page(first, []).page_number.show
    assert original == doc.element.xml
    assert relations == set(doc.part.rels)

    first.header.paragraphs[0].text = "Текст"
    first.footer.paragraphs[0]._p.append(_simple_field(" PAGE ", "42"))
    second = doc.add_section()
    original = doc.element.xml
    page = read_page(second, [])
    assert page.header_text == "Текст" and page.footer_text == ""
    assert page.page_number.show
    assert original == doc.element.xml
    assert second.header.is_linked_to_previous and second.footer.is_linked_to_previous
    second.header.is_linked_to_previous = False
    assert read_page(second, []).header_text == ""


def test_word_page_field_split_runs_cached_value_and_format_override():
    doc = Document()
    section = doc.sections[0]
    paragraph = section.header.paragraphs[0]
    paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    paragraph.add_run("№ ")
    for markup in [
        '<w:fldChar w:fldCharType="begin"/>',
        "<w:instrText> PA</w:instrText>",
        r"<w:instrText>GE \* ROMAN </w:instrText>",
        '<w:fldChar w:fldCharType="separate"/>',
        "<w:t>IX</w:t>",
        '<w:fldChar w:fldCharType="end"/>',
    ]:
        paragraph._p.append(parse_xml(f'<w:r {nsdecls("w")}>{markup}</w:r>'))
    paragraph.add_run(" • Отчёт")
    section.footer.paragraphs[0].text = "Документация"
    section._sectPr.append(parse_xml(f'<w:pgNumType {nsdecls("w")} w:start="9"/>'))
    warnings = []
    page = read_page(section, warnings)
    assert not warnings
    assert page.header_text == "№  • Отчёт"
    assert page.footer_text == "Документация"
    assert page.page_number.model_dump() == dict(
        show=True, position="top", align="right", format="upperRoman", start_at=9, text_offset=2
    )
    result = _rendered(page)
    assert result.header.paragraphs[0].alignment == WD_ALIGN_PARAGRAPH.RIGHT
    assert result.header._element.xpath(".//w:instrText/text() | .//w:t/text()") == [
        "№ ", " PAGE ", " • Отчёт"
    ]
    assert result._sectPr.xpath("w:pgNumType/@w:fmt") == ["upperRoman"]
    assert result._sectPr.xpath("w:pgNumType/@w:start") == ["9"]
    assert read_page(result, []) == page


def test_other_fields_are_reported_and_not_mistaken_for_page():
    section = Document().sections[0]
    section.different_first_page_header_footer = True
    section.footer.paragraphs[0]._p.append(_simple_field("NUMPAGES", "18"))
    warnings = []
    page = read_page(section, warnings)
    assert page.footer_text == "18"
    assert not page.page_number.show
    assert any("NUMPAGES" in message for message in warnings)
    assert any("первой" in message for message in warnings)


@pytest.mark.parametrize("origin,offset_mm,explicit,expected", [
    ("page", 30, None, "left"),
    ("page", 100, None, "center"),
    ("page", 175, None, "right"),
    ("margin", 70, None, "center"),
    ("margin", 130, None, "right"),
    ("page", None, "left", "left"),
    ("page", None, "right", "right"),
    ("column", None, "center", "center"),
])
def test_floating_page_field_only_reads_one_representation(origin, offset_mm, explicit, expected):
    section = Document().sections[0]
    section.page_width = Mm(210)
    section.left_margin = Mm(30)
    section.right_margin = Mm(20)
    paragraph = section.footer.paragraphs[0]
    position = (f"<wp:align>{explicit}</wp:align>" if explicit is not None
                else f"<wp:posOffset>{Mm(offset_mm)}</wp:posOffset>")
    paragraph.add_run()._r.append(parse_xml(f"""
        <mc:AlternateContent {nsdecls('wp', 'w')}
            xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">
          <mc:Choice Requires="wp">
            <w:drawing><wp:anchor>
              <wp:positionH relativeFrom="{origin}">{position}</wp:positionH>
              <wp:extent cx="{Mm(20)}" cy="{Mm(10)}"/>
              <w:txbxContent><w:p>
                <w:r><w:fldChar w:fldCharType="begin"/></w:r>
                <w:r><w:instrText> PAGE </w:instrText></w:r>
                <w:r><w:fldChar w:fldCharType="separate"/></w:r>
                <w:r><w:t>5</w:t></w:r>
                <w:r><w:fldChar w:fldCharType="end"/></w:r>
              </w:p></w:txbxContent>
            </wp:anchor></w:drawing>
          </mc:Choice>
          <mc:Fallback><w:pict><w:txbxContent><w:p>
            <w:fldSimple w:instr="PAGE"><w:r><w:t>5</w:t></w:r></w:fldSimple>
          </w:p></w:txbxContent></w:pict></mc:Fallback>
        </mc:AlternateContent>
    """))
    original = section.footer._element.xml
    warnings = []
    page = read_page(section, warnings)
    assert section.footer._element.xml == original
    assert page.page_number.show and page.page_number.position == "bottom"
    assert page.page_number.align == expected and page.footer_text == ""
    assert len(warnings) == 1 and "сложном колонтитуле" in warnings[0]
    restored = _rendered(page).footer.paragraphs[0]
    assert restored.alignment == WD_ALIGN_PARAGRAPH[expected.upper()]
    assert restored._p.xpath(".//w:instrText/text()") == [" PAGE "]


def test_floating_field_with_other_text_uses_paragraph_alignment():
    section = Document().sections[0]
    paragraph = section.header.paragraphs[0]
    paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
    paragraph.add_run("Глава ")
    paragraph.add_run()._r.append(parse_xml(f"""
        <w:drawing {nsdecls('wp', 'w')}><wp:anchor>
          <wp:positionH relativeFrom="page"><wp:align>right</wp:align></wp:positionH>
          <w:txbxContent><w:p><w:fldSimple w:instr="PAGE"/></w:p></w:txbxContent>
        </wp:anchor></w:drawing>
    """))
    page = read_page(section, [])
    assert page.header_text == "Глава "
    assert page.page_number.align == "left" and page.page_number.position == "top"


def test_number_format_and_alignment_from_word_styles():
    doc = Document()
    doc.styles["Footer"].paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    section = doc.sections[0]
    section.footer.paragraphs[0]._p.append(_simple_field("PAGE", "a"))
    section._sectPr.append(parse_xml(f'<w:pgNumType {nsdecls("w")} w:fmt="lowerLetter"/>'))
    page = read_page(section, [])
    assert page.page_number.format == "lowerLetter" and page.page_number.align == "center"
    restored = _rendered(page)
    assert restored._sectPr.xpath("w:pgNumType/@w:fmt") == ["lowerLetter"]
    assert not restored._sectPr.xpath("w:pgNumType/@w:start")


def test_unknown_numbering_and_broken_columns_warn_without_blocking_import():
    section = Document().sections[0]
    section._sectPr.append(parse_xml(
        f'<w:pgNumType {nsdecls("w")} w:fmt="hebrew1" w:start="-2"/>'
    ))
    section._sectPr.find(qn("w:cols")).set(qn("w:num"), "invalid")
    warnings = []
    page = read_page(section, warnings)
    assert page.page_number.format == "decimal" and page.page_number.start_at is None
    assert any("hebrew1" in message for message in warnings)
    assert any("начало" in message for message in warnings)
    assert any("колонк" in message for message in warnings)


def test_equal_width_columns_and_separator():
    page = PageLayout(columns={"count": 3, "gap_mm": 6, "separator": True})
    assert page.column_width_mm == page.width_for_column_mm(2) == 51
    section = _rendered(page)
    assert section._sectPr.xpath("w:cols/@w:num") == ["3"]
    assert section._sectPr.xpath("w:cols/@w:space") == [str(Mm(6).twips)]
    assert section._sectPr.xpath("w:cols/@w:sep") == ["1"]
    assert not section._sectPr.xpath("w:cols/w:col")
    warnings = []
    assert read_page(section, warnings).columns == page.columns
    assert not warnings


def test_unequal_width_columns_preserve_twips_and_optional_spacing():
    section = Document().sections[0]
    cols = section._sectPr.find(qn("w:cols"))
    cols.set(qn("w:equalWidth"), "0")
    cols.set(qn("w:sep"), "true")
    for width, gap in [(2100, 105), (3200, 0), (3235, None)]:
        col = OxmlElement("w:col")
        col.set(qn("w:w"), str(width))
        if gap is not None:
            col.set(qn("w:space"), str(gap))
        cols.append(col)

    warnings = []
    page = read_page(section, warnings)
    assert not warnings
    assert page.columns.count == 3 and page.columns.separator
    assert page.column_width_mm == page.width_for_column_mm(3)
    assert Mm(page.width_for_column_mm(1)).twips == 3200
    rebuilt = _rendered(page)
    assert rebuilt._sectPr.xpath("w:cols/@w:num") == ["3"]
    assert rebuilt._sectPr.xpath("w:cols/@w:equalWidth") == ["0"]
    assert rebuilt._sectPr.xpath("w:cols/w:col/@w:w") == ["2100", "3200", "3235"]
    assert rebuilt._sectPr.xpath("w:cols/w:col/@w:space") == ["105", "0"]
    assert read_page(rebuilt, []).columns == page.columns


def test_unequal_columns_are_not_inherited_by_next_single_column_section():
    document = Document()
    page = PageLayout(columns={
        "separator": True, "items": [{"width_mm": 50, "gap_mm": 5}, {"width_mm": 110}]
    })
    configure_section(document.sections[0], page, body_style=document.styles["Normal"])
    configure_section(document.add_section(), PageLayout())
    first, second = document.sections
    assert read_page(first, []).columns == page.columns
    assert read_page(second, []).columns.count == 1
    assert not second._sectPr.xpath("w:cols/w:col | w:cols/@w:sep | w:cols/@w:equalWidth")


def test_page_number_format_and_restart_are_local_to_one_section():
    document = Document()
    configure_section(document.sections[0], PageLayout(
        page_number={"start_at": 0, "format": "upperLetter", "show": False}
    ))
    configure_section(document.add_section(), PageLayout())
    cover, body = document.sections
    number = read_page(cover, []).page_number
    assert number.start_at == 0 and number.format == "upperLetter" and not number.show
    assert not body._sectPr.xpath("w:pgNumType")
    assert body.footer._element.xpath(".//w:instrText/text()") == [" PAGE "]


def test_import_and_rebuild_preserves_equal_sized_sections(tmp_path):
    document = Document()
    section = document.sections[0]
    section.header.paragraphs[0].text = "Связанный заголовок"
    footer = section.footer.paragraphs[0]
    footer.add_run("Страница ")
    footer._p.append(_simple_field(" PAGE ", "1"))
    document.add_paragraph("Первая часть")
    second = document.add_section(WD_SECTION.CONTINUOUS)
    second._sectPr.find(qn("w:cols")).set(qn("w:num"), "2")
    second.footer.is_linked_to_previous = False
    second.footer.paragraphs[0].text = "Без нумерации"
    document.add_paragraph("Вторая часть")
    source = tmp_path / "source.docx"
    document.save(source)
    result = lmd.import_docx(source, tmp_path / "converted")
    rebuilt = Document(lmd.build(result, tmp_path / "out.docx"))
    first, second = rebuilt.sections
    assert second.start_type == WD_SECTION.CONTINUOUS
    assert second._sectPr.xpath("w:cols/@w:num") == ["2"]
    assert first.header.paragraphs[0].text == second.header.paragraphs[0].text == "Связанный заголовок"
    assert first.footer.paragraphs[0].text == "Страница "
    assert first.footer._element.xpath(".//w:instrText/text()") == [" PAGE "]
    assert second.footer.paragraphs[0].text == "Без нумерации"
    assert not second.footer._element.xpath(".//w:instrText")


def test_duplicate_page_layouts_are_deduplicated_with_new_section(tmp_path):
    doc = Document()
    doc.add_paragraph("Раздел 1")
    doc.add_section(WD_SECTION.NEW_PAGE)
    doc.add_paragraph("Раздел 2")
    s3 = doc.add_section(WD_SECTION.NEW_PAGE)
    s3.page_width, s3.page_height = Mm(297), Mm(210)
    s3.orientation = WD_ORIENT.LANDSCAPE
    doc.add_paragraph("Раздел 3")
    src = tmp_path / "dups.docx"
    doc.save(src)
    proj = lmd.load_project(lmd.import_docx(src, tmp_path / "proj"))
    # Only 2 unique page layouts (portrait + landscape), NOT 3!
    assert len(proj.layout.page_layouts) == 2
    assert proj.manifest.cells[1].new_section is True
    rebuilt = Document(lmd.build(proj, tmp_path / "rebuilt.docx"))
    assert len(rebuilt.sections) == 3
    assert rebuilt.sections[2].orientation == WD_ORIENT.LANDSCAPE


def test_page_break_before_new_section_is_suppressed(tmp_path):
    proj = tmp_path / "ns_pb"
    (proj / "cells").mkdir(parents=True)
    (proj / "layout.yaml").write_text(
        "schema_version: 1\npage_layouts:\n  default:\n    start_type: new_page\n",
        encoding="utf-8",
    )
    (proj / "manifest.yaml").write_text(
        "schema_version: 1\nlayout: ./layout.yaml\ndefault_page_layout: default\ncells:\n"
        "  - {id: a, type: text, content: Page 1}\n"
        "  - {id: pb, type: page_break}\n"
        "  - {id: b, type: text, new_section: true, content: Page 2}\n",
        encoding="utf-8",
    )
    out = Document(lmd.build(proj, tmp_path / "out.docx"))
    assert len(out.sections) == 2
    assert not out.element.body.xpath(".//w:br[@w:type='page']")
