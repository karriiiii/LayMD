"""Check editable portable copies through the public API and a reopened DOCX."""

import yaml
from docx import Document
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.enum.table import WD_ROW_HEIGHT_RULE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from docx.shared import Mm, Pt, RGBColor

import lmd


def _preserve(doc, tmp_path):
    path = tmp_path / "source.docx"
    doc.save(path)
    return lmd.import_docx(path, tmp_path / "preserved", preserve_word=True)


def _portable(doc, tmp_path):
    return lmd.make_portable(_preserve(doc, tmp_path), tmp_path / "portable")


def _edit(root, pattern, before, after):
    path, = (root / "cells").glob(pattern)
    content = path.read_text(encoding="utf-8")
    assert before in content
    path.write_text(content.replace(before, after), encoding="utf-8")


def _write_yaml(path, data):
    path.write_text(yaml.safe_dump(data, allow_unicode=True, sort_keys=False), encoding="utf-8")


def test_text_edits_on_both_sides_of_conversion_keep_paragraph_and_run_properties(tmp_path):
    doc = Document()
    paragraph = doc.add_paragraph("Стадия ")
    paragraph.paragraph_format.left_indent = Pt(13.5)
    paragraph.paragraph_format.keep_together = True
    middle = paragraph.add_run("черновая")
    middle.bold = True
    middle.font.size = Pt(16.5)
    middle.font.color.rgb = RGBColor.from_string("28527A")
    middle._r.get_or_add_rPr().append(parse_xml(f'<w:spacing {nsdecls("w")} w:val="-3"/>'))
    paragraph.add_run(" для печати").italic = True

    original = _preserve(doc, tmp_path)
    _edit(original, "*.md", "черновая", "промежуточная")
    portable = lmd.make_portable(original, tmp_path / "portable")
    _edit(portable, "*.md", "промежуточная", "итоговая")
    archive = lmd.pack(portable, tmp_path / "edited.lmd")
    rebuilt = Document(lmd.build(archive, tmp_path / "edited.docx"))
    result, = rebuilt.paragraphs
    assert result.paragraph_format.left_indent == Pt(13.5)
    assert result.paragraph_format.keep_together
    assert result.text == "Стадия итоговая для печати"
    run = next(r for r in result.runs if r.text == "итоговая")
    assert run.bold and run.font.size == Pt(16.5)
    assert str(run.font.color.rgb) == "28527A"
    assert run._r.xpath("w:rPr/w:spacing/@w:val") == ["-3"]
    assert result.runs[-1].italic


def test_section_geometry_and_distinct_word_headers_and_footers(tmp_path):
    doc = Document()
    doc.settings.odd_and_even_pages_header_footer = True
    first = doc.sections[0]
    first.page_width, first.page_height = Mm(210), Mm(297)
    first.different_first_page_header_footer = True
    first.first_page_header.paragraphs[0].text = "Обложка"
    first.header.paragraphs[0].add_run("Отчёт").italic = True
    first.even_page_footer.paragraphs[0].text = "Чётный лист"
    doc.add_paragraph("Введение")
    second = doc.add_section(WD_SECTION.ODD_PAGE)
    second.page_width, second.page_height = Mm(420), Mm(297)
    second.orientation = WD_ORIENT.LANDSCAPE
    second.left_margin = Mm(21.3)
    second.footer.is_linked_to_previous = False
    footer = second.footer.paragraphs[0]
    footer.add_run("Лист ").bold = True
    footer._p.append(parse_xml(f'<w:fldSimple {nsdecls("w")} w:instr="PAGE"/>'))
    doc.add_paragraph("Приложение")

    portable = _portable(doc, tmp_path)
    rebuilt = Document(lmd.build(portable, tmp_path / "pages.docx"))
    cover, appendix = rebuilt.sections
    assert (cover.page_width.twips, cover.page_height.twips) == (Mm(210).twips, Mm(297).twips)
    assert cover.different_first_page_header_footer
    assert cover.first_page_header.paragraphs[0].text == "Обложка"
    assert rebuilt.settings.odd_and_even_pages_header_footer
    assert appendix.start_type == WD_SECTION.ODD_PAGE
    assert appendix.orientation == WD_ORIENT.LANDSCAPE
    assert (appendix.page_width.twips, appendix.page_height.twips) == (Mm(420).twips, Mm(297).twips)
    assert appendix.left_margin.twips == Mm(21.3).twips
    assert appendix.header.is_linked_to_previous and appendix.header.paragraphs[0].runs[0].italic
    assert appendix.even_page_footer.paragraphs[0].text == "Чётный лист"
    assert not appendix.footer.is_linked_to_previous
    text = appendix.footer.paragraphs[0]
    assert text.text == "Лист " and text.runs[0].bold
    assert text._p.xpath("w:fldSimple/@w:instr") == ["PAGE"]


def test_table_edits_keep_spans_exact_height_and_word_borders(tmp_path):
    doc = Document()
    table = doc.add_table(3, 3)
    table.cell(0, 0).merge(table.cell(1, 1)).text = "Регион"
    table.cell(0, 2).text = "Всего"
    table.cell(1, 2).text = "План"
    table.rows[2].height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
    table.rows[2].height = Pt(23.75)
    table.rows[2]._tr.get_or_add_trPr().append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
    cell = table.cell(2, 0)
    cell.text = "Запад"
    cell._tc.get_or_add_tcPr().append(parse_xml(
        f'<w:tcBorders {nsdecls("w")}><w:bottom w:val="double" w:color="AD435E" w:sz="14"/></w:tcBorders>'
    ))

    portable = _portable(doc, tmp_path)
    _edit(portable, "*.yaml", "Запад", "Север")
    rebuilt = Document(lmd.build(portable, tmp_path / "table.docx"))
    result, = rebuilt.tables
    assert result.cell(1, 1)._tc is result.cell(0, 0)._tc
    assert result.cell(1, 1).text == "Регион"
    assert result.rows[2].height == Pt(23.75)
    assert result.rows[2].height_rule == WD_ROW_HEIGHT_RULE.EXACTLY
    assert result.rows[2]._tr.xpath("w:trPr/w:cantSplit")
    edited = result.cell(2, 0)
    assert edited.text == "Север"
    assert edited._tc.xpath("w:tcPr/w:tcBorders/w:bottom[@w:val='double' and @w:sz='14']/@w:color") == ["AD435E"]


def test_changed_role_takes_precedence_over_saved_word_formatting(tmp_path):
    doc = Document()
    paragraph = doc.add_paragraph("Заключение")
    paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    paragraph.runs[0].font.size = Pt(9)
    portable = _portable(doc, tmp_path)
    layout = portable / "layout.yaml"
    rules = yaml.safe_load(layout.read_bytes())
    rules["block_rules"]["summary"] = {"align": "center", "size_pt": 21}
    _write_yaml(layout, rules)
    manifest = portable / "manifest.yaml"
    data = yaml.safe_load(manifest.read_bytes())
    data["cells"][0]["role"] = "summary"
    _write_yaml(manifest, data)

    paragraph, = Document(lmd.build(portable, tmp_path / "role.docx")).paragraphs
    assert paragraph.text == "Заключение"
    assert paragraph.style.paragraph_format.alignment == WD_ALIGN_PARAGRAPH.CENTER
    assert paragraph.style.font.size == Pt(21)
    assert paragraph.alignment in (None, WD_ALIGN_PARAGRAPH.CENTER)
    assert paragraph.runs[0].font.size in (None, Pt(21))


def test_insert_and_reorder_keep_word_properties_with_their_original_cells(tmp_path):
    doc = Document()
    doc.add_paragraph("Первый").paragraph_format.space_before = Pt(9)
    doc.add_table(1, 1).cell(0, 0).text = "Таблица"
    doc.add_paragraph("Второй").paragraph_format.space_before = Pt(18)
    portable = _portable(doc, tmp_path)
    manifest = portable / "manifest.yaml"
    data = yaml.safe_load(manifest.read_bytes())
    first, table, second = data["cells"]
    added = {"type": "text", "id": "inserted", "content": "Добавленный **блок**"}
    data["cells"] = [second, added, table, first]
    _write_yaml(manifest, data)

    rebuilt = Document(lmd.build(portable, tmp_path / "reordered.docx"))
    assert [p.text for p in rebuilt.paragraphs] == ["Второй", "Добавленный блок", "Первый"]
    second, inserted, first = rebuilt.paragraphs
    assert second.paragraph_format.space_before == Pt(18)
    assert first.paragraph_format.space_before == Pt(9)
    assert inserted.runs[-1].bold and inserted.paragraph_format.space_before is None
    assert rebuilt.tables[0].cell(0, 0).text == "Таблица"
