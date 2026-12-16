"""Package-level interoperability tests using generated Word documents."""

from io import BytesIO
from pathlib import Path
from zipfile import ZipFile

import pytest
from docx import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

from lmd.errors import LmdError
from lmd.word_parts import join_parts, split_parts

IMAGE = Path(__file__).resolve().parents[1] / "examples" / "sample_report" / "assets" / "loans.png"


def _parts(doc):
    stream = BytesIO()
    doc.save(stream)
    with ZipFile(stream) as archive:
        return {name: archive.read(name) for name in archive.namelist()}


def test_word_package_retains_only_supported_parts_and_maps_images():
    doc = Document()
    doc.add_paragraph("Начало")
    doc.add_picture(str(IMAGE), width=Cm(3))
    doc.styles["Normal"].font.size = Pt(14)
    first = doc.sections[0]
    first.header.paragraphs[0].text = "Верхний колонтитул"
    field = OxmlElement("w:fldSimple")
    field.set(qn("w:instr"), " PAGE ")
    first.footer.paragraphs[0]._p.append(field)
    second = doc.add_section()
    second._sectPr.find(qn("w:cols")).set(qn("w:num"), "2")
    doc.add_paragraph("Конец")
    doc.core_properties.author = "Удаляется при экспорте"
    images = {"illustration": IMAGE.read_bytes(), "copy": IMAGE.read_bytes()}
    parts, media = split_parts(doc, images)
    assert media == {"word/media/image1.png": "illustration"}
    assert not any(k.startswith(("customXml/", "docProps/", "word/media/")) for k in parts)
    assert b"customXml" not in parts["word/_rels/document.xml.rels"]
    assert b"docProps" not in parts["_rels/.rels"]
    restored = join_parts(parts, media, images)
    before, after = _parts(doc), _parts(restored)
    for name in ("word/document.xml", "word/styles.xml", "word/header1.xml",
                 "word/footer1.xml", "word/media/image1.png"):
        assert before[name] == after[name]
    assert restored.core_properties.author != doc.core_properties.author


@pytest.mark.parametrize("target", ["https://example.org/docs", "mailto:contact@example.org"])
def test_external_hyperlinks_survive(target):
    doc = Document()
    rid = doc.part.relate_to(target, RT.HYPERLINK, is_external=True)
    parts, media = split_parts(doc, {})
    assert join_parts(parts, media, {}).part.rels[rid].target_ref == target


def test_unsupported_external_relationship_is_rejected():
    doc = Document()
    doc.part.relate_to("https://example.org/picture.png", RT.IMAGE, is_external=True)
    with pytest.raises(LmdError):
        split_parts(doc, {})


def test_missing_image_has_clear_error():
    doc = Document()
    doc.add_picture(str(IMAGE))
    with pytest.raises(LmdError, match="изображение"):
        split_parts(doc, {})
    parts, media = split_parts(doc, {"chart": IMAGE.read_bytes()})
    with pytest.raises(LmdError, match="изображения"):
        join_parts(parts, media, {})


@pytest.mark.parametrize("name", ["word/other.xml", "word/vbaProject.bin", "../extra.xml"])
def test_only_named_parts_can_be_restored(name):
    parts, media = split_parts(Document(), {})
    parts[name] = b"<root/>"
    with pytest.raises(LmdError):
        join_parts(parts, media, {})


def test_reject_modified_content_type():
    parts, media = split_parts(Document(), {})
    parts["[Content_Types].xml"] = b"<Types/>"
    with pytest.raises(LmdError):
        join_parts(parts, media, {})


def test_non_page_field_cannot_be_introduced_on_load():
    doc = Document()
    run = doc.add_paragraph().add_run()
    instruction = OxmlElement("w:instrText")
    instruction.text = " PAGE "
    run._r.append(instruction)
    parts, media = split_parts(doc, {})
    parts["word/document.xml"] = parts["word/document.xml"].replace(b" PAGE ", b" DATE ")
    with pytest.raises(LmdError, match="PAGE"):
        join_parts(parts, media, {})
