"""Portable style and list definitions stay separate from generated content."""

import json
from io import BytesIO

import pytest
from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.oxml.ns import nsmap, qn
from docx.shared import Pt
from lxml import etree

from lmd.document_properties import (
    apply_document,
    capture_document,
    decode_properties,
    encode_properties,
    validate_document,
)
from lmd.errors import LmdError
from lmd.renderer.oxml_utils import new_list, number_paragraph


def _word(tag, **attrs):
    node = OxmlElement("w:" + tag)
    for key, value in attrs.items():
        node.set(qn("w:" + key), str(value))
    return node


def _save(doc):
    data = BytesIO()
    doc.save(data)
    return Document(data)


def _style(document, style_id):
    return next(style for style in document.styles if style.style_id == style_id)


def test_only_referenced_formatting_and_its_dependencies_are_exported():
    doc = Document()
    base = doc.styles.add_style("Base", WD_STYLE_TYPE.PARAGRAPH)
    base.font.name = "Arial"
    child = doc.styles.add_style("Child", WD_STYLE_TYPE.PARAGRAPH)
    child.base_style = base
    child.next_paragraph_style = doc.styles.add_style("Next", WD_STYLE_TYPE.PARAGRAPH)
    child.element.append(_word("link", val="Linked"))
    linked = doc.styles.add_style("Linked", WD_STYLE_TYPE.CHARACTER)
    linked.element.append(_word("link", val="Child"))
    doc.styles.add_style("DO_NOT_EXPORT_UNUSED", WD_STYLE_TYPE.PARAGRAPH)
    number = new_list(doc, start=3)
    base.element.get_or_add_pPr().get_or_add_numPr().get_or_add_numId().val = number
    doc.sections[0].header.paragraphs[0].style = "Child"
    doc.sections[0].footer.paragraphs[0].text = "DO_NOT_EXPORT_FOOTER"
    doc.add_paragraph("DO_NOT_EXPORT_BODY").add_run("DO_NOT_EXPORT_RUN", style="Strong")
    doc.add_table(1, 1, "Table Grid").cell(0, 0).text = "DO_NOT_EXPORT_CELL"
    doc.core_properties.author = "DO_NOT_EXPORT_AUTHOR"
    child.element.append(_word("t", val="DO_NOT_EXPORT_UNKNOWN"))
    doc.settings.element.append(_word("attachedTemplate", val="DO_NOT_EXPORT_TEMPLATE"))
    before = doc.styles.element.xml
    raw = json.dumps(capture_document(doc))
    assert doc.styles.element.xml == before
    assert "DO_NOT_EXPORT" not in raw and "<w:" not in raw and "<a:" not in raw
    props = json.loads(raw)
    ids = {attrs["styleId"] for tag, attrs, _ in props["styles"] if tag == "style"}
    assert {"Child", "Linked", "Next", "Base", "Strong", "TableGrid", "Footer"} <= ids
    assert {"Normal", "NoList", "DefaultParagraphFont", "TableNormal"} <= ids
    assert len(ids) < 20
    assert len(props["numbering"]) == 2
    assert props["numbering"][1][1]["numId"] == str(number)
    assert props["styles"][0][0] == "docDefaults"


def test_restore_styles_defaults_settings_math_and_theme_fonts():
    doc = Document()
    doc.styles["Normal"].style_id = "a"
    doc.styles["Normal"].font.size = Pt(17)
    doc.styles["Normal Table"].style_id = "a1"
    table_style = doc.styles.add_style("Native Table", WD_STYLE_TYPE.TABLE)
    table_style.style_id = "TableNormal"
    table_style.base_style = doc.styles["Normal Table"]
    table_style.element.append(_word("tblPr"))
    table_style.element[-1].append(_word("tblInd", type="dxa", w=99))
    doc.add_table(1, 1, table_style)
    doc.settings.element.find(qn("w:defaultTabStop")).set(qn("w:val"), "452")
    doc.settings.element.find(qn("w:compat")).insert(0, _word("ulTrailSpace"))
    math = doc.settings.element.find(qn("m:mathPr"))
    math.find(qn("m:mathFont")).set(qn("m:val"), "STIX Two Math")
    theme = doc.part.part_related_by(RT.THEME)
    tree = etree.fromstring(theme.blob)
    tree.find(".//a:majorFont/a:latin", nsmap).set("typeface", "Example Font")
    etree.SubElement(tree.find(".//a:minorFont", nsmap), qn("a:font"), script="Cyrl", typeface="PT Sans")
    theme._blob = etree.tostring(tree)
    captured = capture_document(doc)
    out = Document()
    out.settings.odd_and_even_pages_header_footer = True
    out.add_paragraph("Edited paragraph")
    apply_document(out, json.loads(json.dumps(captured)))
    result = _save(out)
    assert result.paragraphs[0].text == "Edited paragraph"
    assert result.paragraphs[0].style.style_id == "a"
    assert result.styles["Normal"].font.size.pt == 17
    assert result.styles.default(WD_STYLE_TYPE.TABLE).style_id == "a1"
    assert _style(result, "TableNormal").base_style.style_id == "a1"
    assert _style(result, "TableNormal").element.xpath("./w:tblPr/w:tblInd/@w:w") == ["99"]
    assert result.settings.odd_and_even_pages_header_footer
    restored = capture_document(result)
    assert restored["settings"] == captured["settings"]
    assert restored["styles"][0] == captured["styles"][0]
    assert restored["theme_fonts"] == captured["theme_fonts"]
    assert restored["theme_fonts"]["majorFont"]["latin"] == "Example Font"
    assert restored["theme_fonts"]["minorFont"]["Cyrl"] == "PT Sans"
    assert result.settings.element.xpath("w:defaultTabStop/@w:val") == ["452"]
    assert result.settings.element.xpath("m:mathPr/m:mathFont/@m:val") == ["STIX Two Math"]
    assert result.settings.element.xpath("w:compat/w:ulTrailSpace")


def test_colliding_generated_style_and_numbering_ids_are_remapped_consistently():
    original = Document()
    native = original.styles.add_style("LMD body", WD_STYLE_TYPE.PARAGRAPH)
    native.style_id = "LmdStyle0"
    native.font.italic = True
    native_num = new_list(original, start=8)
    number_paragraph(original.add_paragraph("Original", native), native_num, 0)
    native_abstract = original.part.numbering_part.element.xpath("w:abstractNum")[-1]
    restart = "{http://schemas.microsoft.com/office/word/2012/wordml}restartNumberingAfterBreak"
    native_abstract.set(restart, "1")
    override = _word("lvlOverride", ilvl=1)
    override.append(_word("startOverride", val=7))
    original.part.numbering_part.element.xpath("w:num")[-1].append(override)

    out = Document()
    generated = out.styles.add_style("LMD body", WD_STYLE_TYPE.PARAGRAPH)
    generated.style_id = "LmdStyle0"
    generated.font.bold = True
    unaffected = out.styles.add_style("LMD header", WD_STYLE_TYPE.PARAGRAPH)
    unaffected.style_id = "LmdStyle1"
    unaffected.base_style = generated
    generated_num = new_list(out, start=5)
    assert generated_num == native_num
    number_paragraph(out.add_paragraph("New", generated), generated_num, 0)
    header = out.sections[0].header.paragraphs[0]
    header.style = generated
    number_paragraph(header, generated_num, 1)
    apply_document(out, capture_document(original))
    # Original references are written after global properties have been installed.
    number_paragraph(out.add_paragraph("Edited", _style(out, "LmdStyle0")), native_num, 0)
    restored = _save(out)
    fresh, edited = restored.paragraphs
    assert fresh.style.style_id not in ("LmdStyle0", "LmdStyle1")
    assert fresh.style.font.bold and edited.style.font.italic
    assert edited.style.name == "LMD body" and edited.style.style_id == "LmdStyle0"
    assert fresh.style.name != edited.style.name
    assert _style(restored, "LmdStyle1").base_style.style_id == fresh.style.style_id
    assert restored.sections[0].header.paragraphs[0].style.style_id == fresh.style.style_id
    new_id = fresh._p.pPr.numPr.numId.val
    assert restored.sections[0].header.paragraphs[0]._p.pPr.numPr.numId.val == new_id
    assert new_id != native_num == edited._p.pPr.numPr.numId.val
    numbering = restored.part.numbering_part.element
    for tag in ("num", "abstractNum"):
        keys = numbering.xpath(f"w:{tag}/@w:{tag}Id")
        assert len(keys) == len(set(keys))
    for number, expected in ((native_num, "8"), (new_id, "5")):
        num = numbering.xpath(f'w:num[@w:numId="{number}"]')[0]
        abstract_id = num.find(qn("w:abstractNumId")).get(qn("w:val"))
        abstract = numbering.xpath(f'w:abstractNum[@w:abstractNumId="{abstract_id}"]')[0]
        assert abstract.find("w:lvl/w:start", nsmap).get(qn("w:val")) == expected
        if number == native_num:
            assert abstract.get(restart) == "1"
            assert num.find("w:lvlOverride/w:startOverride", nsmap).get(qn("w:val")) == "7"


def test_paragraph_and_run_properties_never_include_sections_or_text():
    doc = Document()
    p = doc.add_paragraph("Only the body", "Heading 1")
    p.paragraph_format.left_indent = Pt(6)
    p.paragraph_format.tab_stops.add_tab_stop(Pt(40))
    p.paragraph_format.keep_together = False
    number_paragraph(p, 4, 2)
    p._p.pPr.append(_word("sectPr"))
    run = p.add_run("Another text", style="Strong")
    run.bold = True
    run.font.size = Pt(13)
    run._r.rPr.append(_word("drawing"))
    run._r.rPr[0].set(qn("r:id"), "rId99")
    for tag, element in [("pPr", p._p.pPr), ("rPr", run._r.rPr)]:
        raw = json.dumps(encode_properties(element))
        assert all(key not in raw for key in ("sectPr", "drawing", "Only", "Another", "rId99"))
        restored = decode_properties(tag, json.loads(raw))
        assert encode_properties(restored) == encode_properties(element)
    assert encode_properties(None) == []


def test_missing_optional_parts_are_not_created_during_capture():
    doc = Document()
    for rid, rel in list(doc.part.rels.items()):
        if rel.reltype in (RT.NUMBERING, RT.THEME, RT.STYLES, RT.SETTINGS, RT.FONT_TABLE):
            doc.part.drop_rel(rid)
    before = set(doc.part.rels)
    assert capture_document(doc) == {"styles": [], "numbering": [], "settings": [], "theme_fonts": {}}
    assert before == set(doc.part.rels)
    source = Document()
    number_paragraph(source.add_paragraph("Source"), new_list(source, start=4), 0)
    apply_document(doc, capture_document(source))
    result = _save(doc)
    assert result.part.numbering_part.element.xpath("w:abstractNum/w:lvl[1]/w:start/@w:val") == ["4"]
    assert capture_document(result)["font_table"] == capture_document(source)["font_table"]


def test_word_font_declarations_preserve_aliases_without_embedded_fonts():
    original = Document()
    part = original.part.part_related_by(RT.FONT_TABLE)
    root = etree.fromstring(part.blob)
    font = _word("font", name="Arial MT")
    font.extend([_word("altName", val="Arial"), _word("charset", val="01"),
                 _word("family", val="swiss"), _word("pitch", val="variable")])
    binary = _word("embedRegular", fontKey="DO_NOT_EXPORT")
    binary.set(qn("r:id"), "rId99")
    font.append(binary)
    root.append(font)
    part._blob = etree.tostring(root)
    raw = json.dumps(capture_document(original))
    assert "DO_NOT_EXPORT" not in raw and "rId99" not in raw and "embedRegular" not in raw
    props = json.loads(raw)
    out = Document()
    apply_document(out, props)
    restored = _save(out)
    assert capture_document(restored)["font_table"] == props["font_table"]
    fonts = restored.part.part_related_by(RT.FONT_TABLE)
    assert not fonts.rels
    rebuilt = etree.fromstring(fonts.blob)
    alias = rebuilt.find("w:font[@w:name='Arial MT']", nsmap)
    assert alias.find(qn("w:altName")).get(qn("w:val")) == "Arial"
    assert alias.find(qn("w:charset")).get(qn("w:val")) == "01"
    assert alias.find(qn("w:family")).get(qn("w:val")) == "swiss"
    assert alias.find(qn("w:pitch")).get(qn("w:val")) == "variable"
    assert len(alias) == 4
    props.pop("font_table")
    legacy = Document()
    before = legacy.part.part_related_by(RT.FONT_TABLE).blob
    apply_document(legacy, props)
    assert legacy.part.part_related_by(RT.FONT_TABLE).blob == before


@pytest.mark.parametrize("change", [
    {"extra": {}}, {"settings": ""}, {"settings": [["attachedTemplate", {}]]},
    {"settings": [["defaultTabStop", {"val": "text"}]]},
    {"settings": [["mathPr", {}, [["mathFont", {"val": 5}]]]]},
    {"settings": [["compat", {}, [["compatSetting", {"name": "compatibilityMode", "uri": "other"}]]]]},
    {"styles": [["style", {"type": "paragraph", "styleId": "A"}, [["p", {}, []]]]]},
    {"styles": [["style", {"type": "paragraph", "styleId": "A"}, []]] * 2},
    {"styles": [["style", {"type": "unknown", "styleId": "A"}, []]]},
    {"numbering": [["num", {"numId": "0"}, []]]},
    {"numbering": [["num", {"numId": "1"}, [["abstractNumId", {"val": "12"}]]]]},
    {"numbering": [["abstractNum", {"abstractNumId": "1"}, [["lvl", {"ilvl": "9"}, []]]]]},
    {"theme_fonts": {"minorFont": {"latin": 0}}}, {"theme_fonts": {"external": {}}},
    {"font_table": None}, {"font_table": [["font", {"name": 42}, []]]},
    {"font_table": [["font", {"name": "Arial"}, []]] * 2},
    {"font_table": [["font", {"name": "Arial"}, [["embedRegular", {"r:id": "rId19"}]]]]},
    {"font_table": [["font", {"name": "Arial"}, [["charset", {"val": "zz"}]]]]},
    {"font_table": [["font", {"name": "Arial"}, [["sig", {"usb0": "incorrect"}]]]]},
])
def test_reject_incompatible_data_before_writing(change):
    doc = Document()
    props = capture_document(doc) | change
    before = doc.styles.element.xml, doc.settings.element.xml
    with pytest.raises(LmdError):
        validate_document(props)
    with pytest.raises(LmdError):
        apply_document(doc, props)
    assert (doc.styles.element.xml, doc.settings.element.xml) == before


@pytest.mark.parametrize("bad", [
    [["sectPr", {}, []]], [["pStyle", {"val": 1}]], [["ind", {"left": "wrong"}]],
    [["numPr", {}, [["ilvl", {"val": "100"}]]]], [["tabs", {}, [["tab", {"val": "left"}]]]],
    [["keepNext", {"val": "sometimes"}]], [["rPr", {}, [["t", {}]]]], [["numPr", {"id": "1"}, []]],
    [["rPr", {}, [["rFonts", {"r:id": "other"}]]]], [["t", {}]], [[[], {}]], "invalid", None,
])
def test_reject_content_and_bad_formatting(bad):
    with pytest.raises(LmdError):
        decode_properties("pPr", bad)
