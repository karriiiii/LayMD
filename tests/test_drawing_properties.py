"""Editable text and local images remain the only content in a drawing overlay."""

import json
from io import BytesIO
from pathlib import Path

import pytest
from docx import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm

import lmd
from lmd.drawing_properties import (
    apply_drawings, capture_drawings, drawing_main, validate_drawings,
)
from lmd.errors import LmdError

_PICTURE = Path(__file__).parents[1] / "examples/sample_report/assets/loans.png"
_NS = nsdecls("w", "r", "wp", "a", "pic") + """
    xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
    xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"
    xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
    xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"
"""
_BOX = """<w:txbxContent><w:p><w:pPr><w:jc w:val="center"/></w:pPr>
    <w:r><w:rPr><w:b/></w:rPr><w:t>Исходная метка</w:t></w:r>
    </w:p><w:p/></w:txbxContent>"""
_GROUP = f"""<w:r {_NS}><mc:AlternateContent><mc:Choice Requires="wpg">
    <w:drawing><wp:anchor behindDoc="1">
    <wp:positionH relativeFrom="page"><wp:posOffset>-48000</wp:posOffset></wp:positionH>
    <wp:extent cx="540000" cy="360000"/><wp:wrapNone/>
    <wp:docPr id="16" name="Описание" descr="Описание" title="Описание"/>
    <a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup">
    <wpg:wgp><wpg:grpSpPr/><pic:pic><pic:blipFill><a:blip r:embed="rId308"/></pic:blipFill></pic:pic>
    <wps:wsp><wps:txbx>{_BOX}</wps:txbx></wps:wsp></wpg:wgp></a:graphicData></a:graphic>
    </wp:anchor></w:drawing></mc:Choice><mc:Fallback>
    <w:pict><v:group id="Описание" o:spid="_x0000_s31" o:gfxdata="EMBEDDED_DATA">
    <v:shape style="position:absolute;width:32pt"><v:imagedata r:id="rId309" o:title="Описание"/></v:shape>
    <v:shape alt="Описание"><v:textbox>{_BOX}</v:textbox></v:shape></v:group></w:pict>
    </mc:Fallback></mc:AlternateContent></w:r>"""
_VECTOR = f"""<w:r {_NS}><w:drawing><wp:anchor><wp:wrapTopAndBottom/>
    <a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
    <wps:wsp><wps:spPr><a:prstGeom prst="rect"/></wps:spPr></wps:wsp>
    </a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>"""


def _picture(paragraph, width=3):
    paragraph.add_run().add_picture(str(_PICTURE), width=Cm(width))


def _group(host_text="Исходная подпись"):
    source = Document().add_paragraph()
    source._p.append(parse_xml(_GROUP))
    source.add_run(host_text)
    doc = Document()
    _picture(doc.add_paragraph())
    doc.add_paragraph("Исходная метка")
    host = doc.add_paragraph(host_text, style="Heading 2")
    host.runs[0].italic = True
    return source, doc


def test_portable_markdown_edits_and_later_formula_in_frame(tmp_path):
    source, _ = _group()
    rid, _ = source.part.get_or_add_image(str(_PICTURE))
    source._p.xpath(".//a:blip")[0].set(qn("r:embed"), rid)
    source._p.xpath(".//w:pict//*[@r:id]")[0].set(qn("r:id"), rid)
    source.part.document.save(tmp_path / "source.docx")
    preserved = lmd.import_docx(tmp_path / "source.docx", tmp_path / "preserved", preserve_word=True)
    portable = lmd.make_portable(preserved, tmp_path / "portable")
    for path in (portable / "cells").glob("*.md"):
        text = path.read_text(encoding="utf-8").replace("Исходная", "Новая")
        path.write_text(text, encoding="utf-8")
        if "метка" in text:
            frame = path
    archive = lmd.pack(portable, tmp_path / "portable.lmd")
    rebuilt = Document(lmd.build(archive, tmp_path / "edited.docx"))
    host, = rebuilt.paragraphs
    assert host.text == "Новая подпись"
    assert host._p.xpath(".//w:txbxContent//w:t/text()") == ["Новая метка"] * 2
    assert len(host._p.xpath(".//wp:anchor")) == 1
    assert host._p.xpath(".//a:blip/@r:embed") == host._p.xpath(".//w:pict//@r:id")

    frame.write_text("**Новая метка** $x^2$", encoding="utf-8")
    changed = Document(lmd.build(portable, tmp_path / "formula.docx"))
    image, label, caption = changed.paragraphs
    assert image._p.xpath(".//wp:inline")
    assert label.text.strip() == "Новая метка" and label.runs[0].bold
    assert len(label._p.xpath(".//m:oMath")) == 1
    assert caption.text == "Новая подпись"


@pytest.mark.parametrize("host_text", ["Исходная подпись", "Исходная метка"])
def test_edit_label_caption_and_alt_in_both_representations(host_text):
    source, doc = _group(host_text)
    before = source._p.xml
    assert drawing_main(source, doc.paragraphs) == 2
    encoded = json.dumps(capture_drawings(source, doc.paragraphs), ensure_ascii=False)
    assert source._p.xml == before
    for omitted in ("Исходная", "Описание", "rId308", "rId309", "EMBEDDED_DATA", "gfxdata", "loans.png"):
        assert omitted not in encoded
    properties = json.loads(encoded)
    validate_drawings(properties)
    image, frame, host = doc.paragraphs
    frame.text = "Изменённая метка"
    host.runs[0].text = "Изменённая подпись"
    image._p.xpath(".//wp:docPr")[0].set("descr", "Доступное описание")
    rel, = image._p.xpath(".//a:blip/@r:embed")
    apply_drawings(doc.paragraphs, properties)
    stream = BytesIO()
    doc.save(stream)
    restored = Document(stream)
    host, = restored.paragraphs
    assert host.text == "Изменённая подпись" and host.runs[-1].italic
    assert host.style.name == "Heading 2"
    assert host._p.xpath(".//w:txbxContent//w:t/text()") == ["Изменённая метка"] * 2
    assert len(host._p.xpath(".//w:txbxContent//w:b")) == 2
    assert host._p.xpath(".//w:txbxContent//w:jc/@w:val") == ["center"] * 2
    assert host._p.xpath(".//wp:positionH/wp:posOffset/text()") == ["-48000"]
    assert len(host._p.xpath(".//wp:anchor/wp:wrapNone")) == 1
    assert host._p.xpath(".//wp:docPr/@descr") == ["Доступное описание"]
    assert host._p.xpath(".//w:pict//@*[local-name()='title']") == ["Доступное описание"]
    assert host._p.xpath(".//a:blip/@r:embed | .//w:pict//@r:id") == [rel, rel]
    assert restored.part.rels[rel].reltype == RT.IMAGE
    assert restored.part.rels[rel].target_part.blob == _PICTURE.read_bytes()


def test_two_inline_drawings_in_one_run_keep_distinct_alt_text():
    source = Document().add_paragraph()
    run = source.add_run()
    doc = Document()
    for label in ("Первый", "Второй"):
        run.add_picture(str(_PICTURE))
        host = doc.add_paragraph()
        _picture(host)
        host._p.xpath(".//wp:docPr")[0].set("descr", label)
    properties = capture_drawings(source, doc.paragraphs)
    apply_drawings(doc.paragraphs, properties)
    host, = doc.paragraphs
    assert len(host.runs) == 1
    assert host._p.xpath(".//wp:docPr/@descr") == ["Первый", "Второй"]


def test_single_image_and_vector_only_hosts_keep_paragraph_properties():
    doc = Document()
    source = Document().add_paragraph()
    _picture(source, width=7)
    host = doc.add_paragraph(style="Caption")
    _picture(host)
    props = capture_drawings(source, [host])
    assert props and "loans.png" not in props["runs"][0]["xml"]
    apply_drawings([host], props)
    shape, = doc.inline_shapes
    assert shape.width == Cm(7)
    assert host.style.name == "Caption"
    source = Document().add_paragraph()
    source._p.append(parse_xml(_VECTOR))
    empty = doc.add_paragraph(style="Heading 3")
    props = capture_drawings(source, [empty])
    assert props
    empty.text = "Новый абзац"
    before = empty._p.xml
    apply_drawings([empty], props)
    assert empty._p.xml == before
    empty.clear()
    apply_drawings([empty], props)
    assert empty.style.name == "Heading 3"
    assert len(empty._p.xpath(".//wp:anchor/wp:wrapTopAndBottom")) == 1


def test_anchor_after_text_and_unsupported_mixed_runs():
    source = Document().add_paragraph("Текст")
    source._p.append(parse_xml(_VECTOR))
    host = Document().add_paragraph("Текст")
    props = capture_drawings(source, [host])
    assert props["runs"][0]["after"] is True
    apply_drawings([host], props)
    assert host._p.xpath("./w:r[last()]/w:drawing")
    source.add_run(" ещё")
    host.text = source.text
    assert capture_drawings(source, [host]) == {}
    source.runs[1].add_text("текст в рисунке")
    host.text = source.text
    assert capture_drawings(source, [host]) == {}
    assert capture_drawings(host, [host]) == {}


@pytest.mark.parametrize("change", [
    "formula", "host_formula", "paragraph", "added_text", "link", "missing_image", "break", "section", "table",
])
def test_stale_group_leaves_all_edited_content_untouched(change):
    source, doc = _group()
    props = capture_drawings(source, doc.paragraphs)
    assert props
    image, frame, host = doc.paragraphs
    if change in {"formula", "host_formula"}:
        p = frame if change == "formula" else host
        p._p.append(parse_xml(f'<m:oMath {nsdecls("m")}><m:r><m:t>x</m:t></m:r></m:oMath>'))
    elif change == "paragraph":
        doc.add_paragraph("Ещё один абзац")
    elif change == "added_text":
        image.add_run("Дополнение")
    elif change == "link":
        frame._p.append(parse_xml(f'<w:hyperlink {nsdecls("w")}><w:r><w:t>ссылка</w:t></w:r></w:hyperlink>'))
    elif change == "missing_image":
        image.text = "Новый текст"
    elif change == "break":
        frame.add_run().add_break()
    elif change == "section":
        frame._p.get_or_add_pPr().append(OxmlElement("w:sectPr"))
    elif change == "table":
        frame._p.addnext(doc.add_table(1, 1)._tbl)
    before = doc.element.xml
    apply_drawings(doc.paragraphs, props)
    assert doc.element.xml == before


@pytest.mark.parametrize("change", [
    "field", "object", "text", "link", "uri", "doctype", "xml", "missing_drawing", "index", "overlap",
    "stamp", "count", "mirror", "unbound", "type", "outside", "style",
])
def test_invalid_overlay_rejected_before_mutation(change):
    source, doc = _group()
    props = capture_drawings(source, doc.paragraphs)
    item, = props["runs"]
    if change in {"field", "object", "text", "outside"}:
        fragment = {"field": "<w:instrText/>", "object": "<w:object/>",
                    "text": "<w:t>текст</w:t>", "outside": "<w:t/>"}[change]
        item["xml"] = item["xml"].replace("<wp:wrapNone/>", fragment)
    elif change == "link":
        item["xml"] = item["xml"].replace("r:embed", "r:link")
    elif change == "uri":
        item["xml"] = item["xml"].replace('uri="http:', 'uri="unknown:')
    elif change == "style":
        item["xml"] = item["xml"].replace("32pt", "url(example)")
    elif change == "doctype":
        item["xml"] = "<!DOCTYPE x>" + item["xml"]
    elif change == "xml":
        item["xml"] = "<w:r"
    elif change == "missing_drawing":
        props["runs"].append({"xml": f"<w:r {_NS}/>", "boxes": [], "after": True})
    elif change == "index":
        item["boxes"][0][0] = 5
    elif change == "overlap":
        props["main"] = 0
    elif change == "stamp":
        item["boxes"][0][1] = "1"
    elif change == "count":
        item["boxes"].pop()
    elif change == "mirror":
        item["xml"] = item["xml"].replace('r:id="0"', 'r:id="2"')
    elif change == "unbound":
        props["count"] += 1
    elif change == "type":
        props["main"] = False
    before = doc.element.xml
    with pytest.raises(LmdError):
        validate_drawings(props)
    with pytest.raises(LmdError):
        apply_drawings(doc.paragraphs, props)
    assert doc.element.xml == before

