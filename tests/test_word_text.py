"""Synthetic Word XML edits. No source documents or template files required."""

import pytest
from docx import Document
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph
from lxml import etree

from lmd.word_text import fill_paragraph, patch_paragraph, strip_paragraph


def test_local_replacements_keep_runs_styles_and_bookmark():
    p = Document().add_paragraph(style="Heading 1")
    p.add_run("Книга ")
    bookmark = OxmlElement("w:bookmarkStart")
    p._p.append(bookmark)
    p.add_run("2025").bold = True
    p.add_run(" года, ")
    p.add_run("том 1").italic = True
    p.add_run(".")
    old_runs = [r._r for r in p.runs]
    styles = [etree.tostring(node) for node in p._p.xpath("./w:pPr | .//w:rPr")]
    assert patch_paragraph(p._p, "Книга 2025 года, том 1.", "Книга 2026 года, том 24.")
    assert [r.text for r in p.runs] == ["Книга ", "2026", " года, ", "том 24", "."]
    assert [r._r for r in p.runs] == old_runs
    assert bookmark.getnext() is old_runs[1]
    assert [etree.tostring(node) for node in p._p.xpath("./w:pPr | .//w:rPr")] == styles


def test_cross_run_replacement_and_insertion_keep_unedited_fragments():
    p = Document().add_paragraph("«")
    p.add_run("AB").bold = True
    p.add_run("CD").italic = True
    p.add_run("»")
    assert patch_paragraph(p._p, p.text, "«123456»")
    assert [r.text for r in p.runs] == ["«", "123", "456", "»"]
    assert patch_paragraph(p._p, p.text, "Начало «123456», конец")
    assert [r.text for r in p.runs] == ["Начало «", "123", "456", "», конец"]


def test_suffix_at_word_boundary_belongs_to_styled_word():
    p = Document().add_paragraph("An ")
    p.add_run("item").bold = True
    p.add_run(".")
    assert patch_paragraph(p._p, p.text, "An items.")
    assert [r.text for r in p.runs] == ["An ", "items", "."]


def test_multiple_text_nodes_in_one_run_preserve_spaces_and_escaping():
    p = Document().add_paragraph("one")
    p.runs[0].add_text("two ")
    first, second = p._p.xpath(".//w:t")
    assert patch_paragraph(p._p, p.text, " one & <two> ")
    assert p.text == " one & <two> "
    assert p._p.xpath(".//w:t") == [first, second]
    assert first.get(qn("xml:space")) == second.get(qn("xml:space")) == "preserve"
    assert "&amp;" in p._p.xml and "&lt;" in p._p.xml


def test_unchanged_controls_stay_in_place():
    p = Document().add_paragraph("a\tb\nc")
    controls = p._p.xpath(".//w:tab | .//w:br")
    assert patch_paragraph(p._p, p.text, "1\t23\n456")
    assert p.text == "1\t23\n456"
    assert p._p.xpath(".//w:tab | .//w:br") == controls


def test_hyperlink_label_changes_without_altering_target():
    p = Document().add_paragraph("См. ")
    link = OxmlElement("w:hyperlink")
    link.set(qn("r:id"), "rId11")
    link.append(p.add_run("глава 1")._r)
    p._p.append(link)
    assert patch_paragraph(p._p, "См. глава 1", "См. глава 2")
    assert p.hyperlinks[0].text == "глава 2"
    assert link.get(qn("r:id")) == "rId11"


def test_delete_and_repopulate_empty_runs():
    p = Document().add_paragraph()
    p.add_run("ABC").bold = True
    p.add_run("123")
    assert patch_paragraph(p._p, "ABC123", "")
    assert p.text == "" and len(p.runs) == 2 and p.runs[0].bold
    assert patch_paragraph(p._p, "", "Число")
    assert p.text == "Число" and p.runs[0].text == "Число" and p.runs[0].bold


@pytest.mark.parametrize("empty_run", [False, True])
def test_insert_into_blank_paragraph(empty_run):
    p = Document().add_paragraph(style="Heading 2")
    if empty_run:
        p.add_run().italic = True
    assert patch_paragraph(p._p, "", " Введение")
    assert p.text == " Введение" and p.style.name == "Heading 2"
    assert len(p.runs) == 1 and bool(p.runs[0].italic) == empty_run
    before = etree.tostring(p._p)
    assert patch_paragraph(p._p, p.text, p.text)
    assert etree.tostring(p._p) == before


@pytest.mark.parametrize("before,after", [
    ("wrong", "new"), ("old\t", "new"), ("old\t", "new\n"), ("old\t", "new\tnext"),
    ("old\t", "new\x01\t"), ("old\t", "new\ud800\t"),
])
def test_rejected_patch_is_atomic(before, after):
    p = Document().add_paragraph("old\t")
    original = etree.tostring(p._p)
    assert not patch_paragraph(p._p, before, after)
    assert etree.tostring(p._p) == original


@pytest.mark.parametrize("node", ["w:fldChar", "w:drawing", "w:pict", "w:instrText", "w:ins", "w:br"])
def test_complex_paragraph_rejected_without_mutation(node):
    p = Document().add_paragraph("old")
    item = OxmlElement(node)
    if node == "w:br":
        item.set(qn("w:type"), "page")
    p.runs[0]._r.append(item)
    original = etree.tostring(p._p)
    assert not patch_paragraph(p._p, "old", "new")
    assert etree.tostring(p._p) == original


def test_strip_and_fill_round_trip_separate_text_box_paragraphs():
    doc = Document()
    outer = parse_xml("""
        <w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
             xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">
          <w:r><w:t>Outer</w:t><w:tab/><w:lastRenderedPageBreak/></w:r>
          <w:proofErr w:type="spellStart"/>
          <w:hyperlink w:anchor="chapter">
            <w:r><w:rPr><w:i/></w:rPr><w:t>Link</w:t><w:br/></w:r>
          </w:hyperlink>
          <w:r><w:fldChar w:fldCharType="begin"/><w:instrText> PAGE </w:instrText></w:r>
          <w:r><w:fldChar w:fldCharType="separate"/><w:t>42</w:t><w:fldChar w:fldCharType="end"/></w:r>
          <w:r>
            <mc:AlternateContent>
              <mc:Choice><w:drawing><w:txbxContent>
                <w:p><w:r><w:t>Inside</w:t></w:r></w:p>
              </w:txbxContent></w:drawing></mc:Choice>
            </mc:AlternateContent>
            <w:t xml:space="preserve"> Ending </w:t><w:br/><w:br w:type="column"/>
          </w:r>
        </w:p>""")
    inner = outer.xpath(".//w:txbxContent/w:p")[0]
    original = etree.tostring(outer)
    outside, inside = Paragraph(outer, doc).text, Paragraph(inner, doc).text
    assert outside == "Outer\tLink\n42 Ending \n"
    spec = strip_paragraph(outer, outside)
    assert spec and "Outer" not in spec and "Link" not in spec
    assert outer.xpath(".//w:t/text()") == ["Inside"]
    assert outer.xpath(".//w:instrText/text()") == [" PAGE "]
    inner_spec = strip_paragraph(inner, inside)
    assert inner_spec and not outer.xpath(".//w:t/text()")
    stripped = etree.tostring(outer)
    assert not fill_paragraph(outer, spec, outside + "new")
    assert etree.tostring(outer) == stripped
    assert fill_paragraph(outer, spec, outside)
    assert not inner.xpath(".//w:t/text()")
    assert fill_paragraph(inner, inner_spec, inside)
    assert etree.tostring(outer) == original


def test_fill_edited_middle_preserves_unchanged_ends_and_tabs():
    p = Document().add_paragraph("Начало ")
    p.add_run("A").bold = True
    p.add_run("B").italic = True
    p.add_run(" конец\t\n")
    spec = strip_paragraph(p._p, p.text)
    assert spec and p.text == "\t\n"
    assert fill_paragraph(p._p, spec, "Начало 123456 конец\t\n")
    assert [run.text for run in p.runs] == ["Начало ", "123", "456", " конец\t\n"]
    assert p.runs[1].bold and p.runs[2].italic


@pytest.mark.parametrize("new", ["", "слово", " обновлено ", "добавкаслово", "слово!"])
def test_fill_single_slot_and_insertion(new):
    p = Document().add_paragraph("слово")
    spec = strip_paragraph(p._p, p.text)
    assert fill_paragraph(p._p, spec, new)
    assert p.text == new
    if new.startswith(" "):
        assert p._p.xpath(".//w:t/@xml:space") == ["preserve"]


def test_empty_paragraph_keeps_formatting():
    p = Document().add_paragraph(style="Heading 2")
    original = etree.tostring(p._p)
    spec = strip_paragraph(p._p, "")
    assert spec and fill_paragraph(p._p, spec, "")
    assert etree.tostring(p._p) == original
    assert fill_paragraph(p._p, spec, "Заголовок")
    assert p.text == "Заголовок" and p.style.name == "Heading 2"


def test_strip_mismatch_and_bad_specs_do_not_mutate():
    p = Document().add_paragraph("Вход\n")
    original = etree.tostring(p._p)
    assert strip_paragraph(p._p, "Другое") is None
    assert etree.tostring(p._p) == original
    spec = strip_paragraph(p._p, p.text)
    stripped = etree.tostring(p._p)
    for bad in ("", "?", spec + ",x", "1", spec + ",1:0123456789"):
        assert not fill_paragraph(p._p, bad, "Выход\n")
        assert etree.tostring(p._p) == stripped
    assert not fill_paragraph(p._p, spec, "Выход")
    assert etree.tostring(p._p) == stripped


def test_fill_paragraph_two_edits_keep_middle_punctuation_outside_styled_run():
    doc = Document()
    p = doc.add_paragraph("За отчётный период зафиксировано ")
    r1 = p.add_run("14 инцидентов")
    r1.bold = True
    p.add_run(", а среднее время восстановления (MTTR) достигло ")
    r2 = p.add_run("42,8 мин")
    r2.bold = True
    p.add_run(".")

    spec = strip_paragraph(p._p, p.text)
    updated = (
        "За отчётный период зафиксировано 6 инцидентов"
        ", а среднее время восстановления (MTTR) достигло 18,4 мин."
    )
    assert fill_paragraph(p._p, spec, updated)
    assert [r.text for r in p.runs] == [
        "За отчётный период зафиксировано ",
        "6 инцидентов",
        ", а среднее время восстановления (MTTR) достигло ",
        "18,4 мин",
        ".",
    ]
    assert [bool(r.bold) for r in p.runs] == [False, True, False, True, False]


def test_restore_span_preserves_prefix_suffix_and_two_char_separator():
    from lmd.word_text import _digest, _restore_span

    # Prefix added before first run while second run edited (k == left)
    s1 = [(5, _digest("HELLO")), (3, _digest("123"))]
    r1 = _restore_span(s1, "XHELLO456")
    assert "".join(r1) == "XHELLO456"
    assert r1[0] == "XHELLO"

    # Edit in first run while suffix added after last run (k + 1 == right)
    s2 = [(3, _digest("123")), (5, _digest("WORLD"))]
    r2 = _restore_span(s2, "456WORLDY")
    assert "".join(r2) == "456WORLDY"
    assert r2[1] == "WORLDY"

    # 2-char separator ', ' between two edited runs
    s3 = [(2, _digest("10")), (2, _digest(", ")), (2, _digest("20"))]
    r3 = _restore_span(s3, "1000, 2000")
    assert r3 == ["1000", ", ", "2000"]

    # Duplicated stamps in middle must never drop or corrupt text
    s4 = [(3, _digest("abc")), (3, _digest("abc")), (3, _digest("xyz"))]
    r4 = _restore_span(s4, "111abc222")
    assert "".join(r4) == "111abc222"
