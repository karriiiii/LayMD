"""Word paragraph conversion, with real python-docx numbering and relations."""

import pytest
from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_BREAK
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn
from markdown_it import MarkdownIt

from lmd.importer.paragraphs import escape_text, list_info, paragraph_events
from lmd.renderer.oxml_utils import new_list, number_paragraph


@pytest.mark.parametrize("text", [
    "# Заголовок", "+ пункт", "- текст", "---", "3. Число", "2) номер", " > отступ",
    "    текст\tслово   ", "*не курсив* и _не_ выделение", "[подпись](url) <a@b.net>",
    "a\\b и A|B &amp; `x` ~~обычный~~",
])
def test_literal_text_cannot_become_markdown(text):
    parser = MarkdownIt("commonmark").enable(["strikethrough", "table"])
    tokens = parser.parse(escape_text(text))
    assert [t.type for t in tokens] == ["paragraph_open", "inline", "paragraph_close"]
    assert "".join(t.content for t in tokens[1].children) == text


def test_combines_split_runs_and_preserves_emphasis():
    doc = Document()
    p = doc.add_paragraph(style="Heading 1")
    p.add_run("Глава ")
    p.add_run("жир").bold = True
    p.add_run("ный ").bold = True
    p.add_run("курсив").italic = True
    both = p.add_run(" оба")
    both.bold = both.italic = True
    p.add_run(" старое ").font.strike = True
    p.add_run("x*y").font.name = "Consolas"
    char_style = doc.styles.add_style("Inline Code", WD_STYLE_TYPE.CHARACTER)
    p.add_run(" и ")
    p.add_run("`a`", style=char_style)
    assert paragraph_events(p, []) == [
        ("text", "Глава **жирный** *курсив* ***оба*** ~~старое~~ `x*y` и `` `a` ``")
    ]


def test_underline_superscript_subscript_and_literal_angle_brackets():
    p = Document().add_paragraph("H")
    p.add_run("2").font.subscript = True
    p.add_run("O, м")
    p.add_run("2").font.superscript = True
    p.add_run(" подчёркнуто ").underline = True
    mixed = p.add_run("текст")
    mixed.bold = mixed.underline = mixed.font.subscript = True
    p.add_run(" <u>литерал</u>")
    assert paragraph_events(p, []) == [
        ("text", "H<sub>2</sub>O, м<sup>2</sup> <u>подчёркнуто</u> "
                 r"<sub><u>**текст**</u></sub> \<u\>литерал\</u\>")
    ]


def test_event_order_in_single_run_including_rendered_page_hint():
    p = Document().add_paragraph()
    r = p.add_run("А\nБ")
    r._r.append(OxmlElement("w:lastRenderedPageBreak"))
    drawing, blip = OxmlElement("w:drawing"), OxmlElement("a:blip")
    blip.set(qn("r:embed"), "rId77")
    drawing.append(blip)
    r._r.append(drawing)
    r.add_text("В")
    r.add_break(WD_BREAK.PAGE)
    r.add_text("Г")
    assert paragraph_events(p, []) == [
        ("text", "А  \nБ"), ("image", "rId77"), ("text", "В"),
        ("page_break", ""), ("text", "Г"),
    ]


def test_column_break_kept_as_structural_event():
    p = Document().add_paragraph()
    run = p.add_run("Левая")
    run.add_break(WD_BREAK.COLUMN)
    run.add_text("Правая")
    assert paragraph_events(p, []) == [
        ("text", "Левая"), ("column_break", ""), ("text", "Правая")
    ]


def test_grouped_drawing_choice_keeps_boxes_and_images_once_in_order():
    p = Document().add_paragraph()
    run = p.add_run("Введение")
    alternate = parse_xml("""
        <mc:AlternateContent
            xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
            xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
            xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"
            xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
          <mc:Choice Requires="wpg">
            <w:drawing><wpg:wgp>
              <a:blip r:embed="rId20"/>
              <wps:wsp><wps:txbx><w:txbxContent>
                <w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Схема</w:t></w:r></w:p>
                <w:p><w:r><w:t># начало</w:t></w:r></w:p>
              </w:txbxContent></wps:txbx></wps:wsp>
              <wps:wsp/>
              <a:blip r:embed="rId21"/>
            </wpg:wgp></w:drawing>
          </mc:Choice>
          <mc:Fallback>
            <w:pict><w:txbxContent><w:p><w:r><w:t>Дубль</w:t></w:r></w:p></w:txbxContent></w:pict>
            <w:drawing><a:blip r:embed="rId20"/></w:drawing>
          </mc:Fallback>
        </mc:AlternateContent>""")
    run._r.append(alternate)
    run.add_text("Конец")
    warnings = []
    assert paragraph_events(p, warnings) == [
        ("text", "Введение"), ("image", "rId20"), ("textbox", "**Схема**\n\n\\# начало"),
        ("image", "rId21"), ("text", "Конец"),
    ]
    assert any("Групп" in w for w in warnings)
    assert any("рамок" in w for w in warnings)
    assert any("графические" in w for w in warnings)


def test_textbox_blip_is_not_emitted_twice():
    p = Document().add_paragraph()
    drawing = parse_xml("""
        <w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                   xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                   xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
            <w:txbxContent><w:p><w:r>
              <w:t>До</w:t><w:drawing><a:blip r:embed="rId1"/></w:drawing><w:t>После</w:t>
            </w:r></w:p></w:txbxContent>
        </w:drawing>""")
    p.add_run()._r.append(drawing)
    assert paragraph_events(p, []) == [
        ("textbox", "До"), ("image", "rId1"), ("textbox", "После"),
    ]


def test_character_styles_respect_direct_overrides():
    p = Document().add_paragraph(style="Heading 1")
    p.add_run("Strong", style="Strong")
    p.add_run(" and ")
    p.add_run("Emphasis", style="Emphasis")
    p.add_run(" and plain", style="Strong").bold = False
    assert paragraph_events(p, []) == [("text", "**Strong** and *Emphasis* and plain")]


def test_ambiguous_delimiters_preserve_the_visible_text():
    p = Document().add_paragraph("a")
    p.add_run("!").bold = True
    p.add_run("b")
    warnings = []
    assert paragraph_events(p, warnings) == [("text", "a!b")]
    assert len(warnings) == 1


def test_field_results_and_insertions_visible_only():
    p = Document().add_paragraph()
    instruction = OxmlElement("w:instrText")
    instruction.text = " PAGE "
    p.add_run()._r.append(instruction)
    p.add_run("17 ")
    for tag, text in [("w:fldSimple", "А"), ("w:del", "Б"), ("w:ins", "В")]:
        wrapper = OxmlElement(tag)
        wrapper.append(p.add_run(text)._r)
        p._p.append(wrapper)
    assert paragraph_events(p, []) == [("text", "17 АВ")]
    assert paragraph_events(Document().add_paragraph(), []) == []


def test_nested_field_instructions_do_not_leak_into_text():
    p = Document().add_paragraph()

    def field(kind):
        item = OxmlElement("w:fldChar")
        item.set(qn("w:fldCharType"), kind)
        p.add_run()._r.append(item)

    field("begin")
    field("begin")
    field("separate")
    p.add_run("intermediate")
    field("end")
    field("separate")
    p.add_run("visible")
    field("end")
    warnings = []
    assert paragraph_events(p, warnings) == [("text", "visible")]
    assert len(warnings) == 1


def test_blank_lines_and_edge_breaks_survive_markdown():
    text = "\n\tA\n\nB \n"
    p = Document().add_paragraph(text)
    [(kind, markup)] = paragraph_events(p, [])
    assert kind == "text" and markup == escape_text(text)
    assert MarkdownIt().parse(markup)[1].children[0].content == text


@pytest.mark.parametrize(("target", "expected"), [
    ("https://example.org/a (b)", "https://example.org/a%20%28b%29"),
    ("http://example.org/", "http://example.org/"),
    ("mailto:a@example.org", "mailto:a@example.org"),
    ("file:///example.docx", None), ("#bookmark", None), (None, None),
])
def test_only_supported_hyperlinks_kept(target, expected):
    p = Document().add_paragraph("См. ")
    link = OxmlElement("w:hyperlink")
    if target:
        link.set(qn("r:id"), p.part.relate_to(target, RT.HYPERLINK, is_external=True))
    run = p.add_run("пункт")
    run.italic = True
    link.append(run._r)
    p._p.append(link)
    p.add_run(".")
    warnings = []
    text = f"[*пункт*]({expected})" if expected else "*пункт*"
    assert paragraph_events(p, warnings) == [("text", f"См. {text}.")]
    assert bool(warnings) == (expected is None)


def test_builtin_lists_and_cancellation():
    doc = Document()
    assert list_info(doc.add_paragraph()) is None
    assert list_info(doc.add_paragraph(style="List Number 3"))[:3] == (True, 2, 1)
    p = doc.add_paragraph(style="List Bullet 2")
    assert list_info(p)[:3] == (False, 1, 1)
    number_paragraph(p, 0, 0)
    assert list_info(p) is None


def test_explicit_list_identity_levels_and_start_override():
    doc = Document()
    num_id = new_list(doc, True, 4)
    num = doc.part.numbering_part.element.num_having_numId(num_id)
    num.add_lvlOverride(1).add_startOverride(7)
    root, child, other = [doc.add_paragraph() for _ in range(3)]
    number_paragraph(root, num_id, 0)
    number_paragraph(child, num_id, 1)
    number_paragraph(other, new_list(doc, False, 1), 1)
    assert list_info(root)[:3] == (True, 0, 4)
    assert list_info(child)[:3] == (True, 1, 7)
    assert list_info(other)[:3] == (False, 1, 1)
    assert list_info(root)[3] == list_info(child)[3] != list_info(other)[3]


def test_underlined_whitespace_signature_line_preserved():
    p = Document().add_paragraph("Подпись: ")
    sig = p.add_run("     ")
    sig.underline = True
    events = paragraph_events(p, [])
    assert events == [("text", "Подпись: <u>&#32;&#32;&#32;&#32;&#32;</u>")]
