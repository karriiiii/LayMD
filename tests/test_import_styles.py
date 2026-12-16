"""Round-trip independently authored Word styles through the public LMD API."""

from datetime import datetime, timezone

import pytest
from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

import lmd


def _round_trip(doc, tmp_path):
    source = tmp_path / "source.docx"
    doc.save(source)
    project = lmd.load_project(lmd.import_docx(source, tmp_path / "project"))
    output = lmd.build(project, tmp_path / "result.docx")
    return project, Document(output)


def test_inherited_styles_and_direct_paragraph_overrides_share_markdown(tmp_path):
    doc = Document()
    normal = doc.styles["Normal"]
    normal.font.name = "Georgia"
    normal.font.size = Pt(12)
    normal.paragraph_format.first_line_indent = Cm(1.25)
    parent = doc.styles.add_style("Основной текст", WD_STYLE_TYPE.PARAGRAPH)
    parent.base_style = normal
    parent.font.color.rgb = RGBColor.from_string("334455")
    parent.font.bold = True
    parent.paragraph_format.space_after = Pt(8)
    parent.paragraph_format.keep_together = True
    parent.paragraph_format.line_spacing = Pt(19.5)
    child = doc.styles.add_style("Врезка", WD_STYLE_TYPE.PARAGRAPH)
    child.base_style = parent
    child.font.italic = True
    child.font.bold = False
    child.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    child.paragraph_format.left_indent = Cm(0.5)

    doc.add_paragraph("Введение")
    doc.add_paragraph("Начало", style=child)
    changed = doc.add_paragraph("Изменённые отступы", style=child).paragraph_format
    changed.left_indent = Cm(1.75)
    changed.right_indent = Cm(0.75)
    changed.first_line_indent = Cm(-0.25)
    changed.keep_together = False
    changed.widow_control = True
    changed.space_before = Pt(6)
    changed.space_after = Pt(0)
    changed.line_spacing = Pt(22)
    changed.line_spacing_rule = WD_LINE_SPACING.AT_LEAST
    doc.add_paragraph("Окончание", style=child)
    doc.add_paragraph("Выводы")

    project, result = _round_trip(doc, tmp_path)
    cell, = project.manifest.cells
    assert cell.source.endswith(".md")
    assert project.texts[cell.id].splitlines()[::2] == [p.text for p in doc.paragraphs]
    intro, first, override, last, end = cell.block_roles
    assert intro is end is None
    assert first == last and first != override
    rules = project.layout.block_rules
    assert rules[first].line_spacing_rule == "exact" and rules[first].line_spacing == 19.5
    assert rules[override].line_spacing_rule == "at_least" and rules[override].line_spacing == 22
    assert [p.text for p in result.paragraphs] == [p.text for p in doc.paragraphs]
    intro, first, middle, last, end = [p.style for p in result.paragraphs]
    assert intro == end and first == last
    assert intro != first and middle != first
    for style in (first, middle):
        assert style.font.name == "Georgia" and style.font.size == Pt(12)
        assert str(style.font.color.rgb) == "334455"
        assert style.font.italic and style.font.bold is False
        assert style.paragraph_format.alignment == WD_ALIGN_PARAGRAPH.JUSTIFY
    base = first.paragraph_format
    assert base.line_spacing_rule == WD_LINE_SPACING.EXACTLY and base.line_spacing == Pt(19.5)
    assert base.left_indent.twips == Cm(0.5).twips
    assert base.first_line_indent.twips == Cm(1.25).twips
    assert base.keep_together and base.space_after == Pt(8)
    altered = middle.paragraph_format
    assert altered.line_spacing_rule == WD_LINE_SPACING.AT_LEAST and altered.line_spacing == Pt(22)
    assert altered.keep_together is False and altered.widow_control
    assert altered.space_before == Pt(6) and altered.space_after == Pt(0)
    for name in ("left_indent", "right_indent", "first_line_indent"):
        assert getattr(altered, name) == getattr(changed, name)


def test_inline_marks_and_live_external_link(tmp_path):
    doc = Document()
    p = doc.add_paragraph("H")
    p.add_run("2").font.subscript = True
    p.add_run("O и x")
    p.add_run("3").font.superscript = True
    p.add_run(" ")
    p.add_run("исправление").font.strike = True
    p.add_run(" ")
    p.add_run("термин").underline = True
    p.add_run(" ")
    code = doc.styles.add_style("Inline Code", WD_STYLE_TYPE.CHARACTER)
    p.add_run("print(a_b)", style=code)
    p.add_run(" ")
    target = "https://example.org/docs?part=1&lang=ru#section"
    link = OxmlElement("w:hyperlink")
    link.set(qn("r:id"), p.part.relate_to(target, RT.HYPERLINK, is_external=True))
    label = p.add_run("Справка")
    label.bold = True
    link.append(label._r)
    p._p.append(link)

    project, result = _round_trip(doc, tmp_path)
    cell, = project.manifest.cells
    markdown = project.texts[cell.id]
    for fragment in ("<sub>2</sub>", "<sup>3</sup>", "~~исправление~~", "<u>термин</u>",
                     "`print(a_b)`", f"[**Справка**]({target})"):
        assert fragment in markdown
    paragraph, = result.paragraphs
    assert paragraph.text == p.text
    runs = {run.text: run for run in paragraph.runs}
    assert runs["2"].font.subscript and runs["3"].font.superscript
    assert runs["исправление"].font.strike and runs["термин"].underline
    assert runs["print(a_b)"].font.name == project.layout.block_rules["code"].font
    restored, = paragraph.hyperlinks
    assert restored.text == "Справка" and restored.runs[0].bold
    relation = result.part.rels[restored._hyperlink.get(qn("r:id"))]
    assert relation.is_external and relation.reltype == RT.HYPERLINK
    assert relation.target_ref == target


def test_code_and_quote_preserve_literal_text_and_style(tmp_path):
    doc = Document()
    code = doc.styles.add_style("Source Code", WD_STYLE_TYPE.PARAGRAPH)
    code.base_style = doc.styles["Normal"]
    code.font.name = "Courier New"
    code.font.size = Pt(10)
    doc.styles["Quote"].font.italic = True
    doc.add_heading("Методика", level=2)
    doc.add_paragraph("Первое наблюдение\nВторое наблюдение", style="Quote")
    doc.add_paragraph('if x:\n    print("~~~ **literal**")', style=code)
    doc.add_paragraph("Примечание")
    project, result = _round_trip(doc, tmp_path)
    cell, = project.manifest.cells
    markdown = project.texts[cell.id]
    assert markdown.startswith("## Методика")
    assert "> Первое наблюдение" in markdown and "> Второе наблюдение" in markdown
    assert '~~~~\nif x:\n    print("~~~ **literal**")\n~~~~' in markdown
    assert [p.text for p in result.paragraphs] == [p.text for p in doc.paragraphs]
    heading, quote, source, body = result.paragraphs
    assert heading.style.name == "LMD h2" and body.style.name == "LMD body"
    assert quote.style.name == "LMD quote" and quote.style.font.italic
    assert source.style.font.name == "Courier New" and source.style.font.size == Pt(10)


@pytest.mark.parametrize("created", [
    datetime(2024, 2, 29, tzinfo=timezone.utc),
    datetime(2026, 7, 4, 17, 13, 27, tzinfo=timezone.utc),
])
def test_core_properties_and_explicit_creation_time(tmp_path, created):
    doc = Document()
    doc.add_paragraph("Текст")
    props = doc.core_properties
    props.title = "Исследование"
    props.author = "Тестовый автор"
    props.subject = "Документация"
    props.keywords = "проект, отчёт"
    props.comments = "Короткое описание"
    props.language = "ru-RU"
    props.created = props.modified = created
    project, result = _round_trip(doc, tmp_path)
    meta = project.manifest.meta
    assert meta.description == props.comments
    assert result.core_properties.comments == props.comments
    for key in ("title", "author", "subject", "keywords", "language"):
        assert getattr(meta, key) == getattr(props, key) == getattr(result.core_properties, key)
    assert result.core_properties.created == result.core_properties.modified == created
