"""Keep section geometry and local Word header/footer definitions independently editable."""

import json
from io import BytesIO

import pytest
from docx import Document
from docx.enum.section import WD_SECTION
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Mm

from lmd.errors import LmdError
from lmd.loader.resolver import Project
from lmd.models.layout import Layout, PageLayout
from lmd.models.manifest import Manifest
from lmd.page_properties import apply_pages, capture_pages, validate_pages
from lmd.renderer.sections import configure_section


def _project(names):
    return Project(
        manifest=Manifest(schema_version=1, cells=[]),
        layout=Layout(schema_version=1, page_layouts={name: PageLayout() for name in names}),
    )


def _apply(names, project, properties):
    doc = Document()
    for i, name in enumerate(names):
        section = doc.add_section() if i else doc.sections[0]
        configure_section(section, project.layout.page_layouts[name])
    apply_pages(doc, names, project, json.loads(json.dumps(properties)))
    stream = BytesIO()
    doc.save(stream)
    return Document(stream)


def _capture(doc, names, project):
    warnings = []
    properties = capture_pages(doc, names, project, warnings)
    assert not warnings
    validate_pages(properties)
    return properties


def test_section_columns_numbering_and_all_header_footer_types():
    names = ["cover", "chapter", "next"]
    project = _project(names)
    doc = Document()
    doc.settings.odd_and_even_pages_header_footer = True
    first = doc.sections[0]
    first.different_first_page_header_footer = True
    first.page_width = Mm(250)
    first.gutter = Mm(4)
    types = ("header", "first_page_header", "even_page_header",
             "footer", "first_page_footer", "even_page_footer")
    for kind in types:
        getattr(first, kind).paragraphs[0].text = kind
    second = doc.add_section(WD_SECTION.CONTINUOUS)
    second._sectPr.find(qn("w:cols")).set(qn("w:num"), "2")
    second._sectPr.insert_element_before(parse_xml(
        f'<w:pgNumType {nsdecls("w")} w:fmt="upperRoman" w:start="7"/>'
    ), "w:cols")
    doc.add_section(WD_SECTION.ODD_PAGE)
    doc.add_paragraph("BODY_ONLY")

    properties = _capture(doc, names, project)
    assert "BODY_ONLY" not in json.dumps(properties)
    assert len(properties["stories"]) == 6
    assert len(properties["zones"]) == 3
    rebuilt = _apply(names, project, properties)
    cover, chapter, last = rebuilt.sections
    assert rebuilt.settings.odd_and_even_pages_header_footer
    assert cover.different_first_page_header_footer
    assert cover.page_width.twips == Mm(250).twips and cover.gutter.twips == Mm(4).twips
    for kind in types:
        assert getattr(cover, kind).paragraphs[0].text == kind
        assert getattr(chapter, kind).is_linked_to_previous
        assert getattr(last, kind).paragraphs[0].text == kind
    assert chapter.start_type == WD_SECTION.CONTINUOUS
    assert last.start_type == WD_SECTION.ODD_PAGE
    assert chapter._sectPr.xpath("w:cols/@w:num") == ["2"]
    assert chapter._sectPr.xpath("w:pgNumType/@w:fmt") == ["upperRoman"]
    assert chapter._sectPr.xpath("w:pgNumType/@w:start") == ["7"]


def test_floating_page_field_with_vml_fallback():
    project = _project(["body"])
    doc = Document()
    paragraph = doc.sections[0].footer.paragraphs[0]
    paragraph.add_run()._r.append(parse_xml(f"""
        <mc:AlternateContent {nsdecls('w', 'wp', 'a')}
          xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
          xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
          xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:v="urn:schemas-microsoft-com:vml">
          <mc:Choice Requires="wps">
            <w:drawing><wp:anchor><wp:positionH relativeFrom="page"><wp:posOffset>1234</wp:posOffset></wp:positionH>
              <a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
                <wps:wsp><wps:txbx><w:txbxContent><w:p>
                  <w:r><w:fldChar w:fldCharType="begin"/></w:r>
                  <w:r><w:instrText> PAGE </w:instrText></w:r>
                  <w:r><w:fldChar w:fldCharType="end"/></w:r>
                </w:p></w:txbxContent></wps:txbx></wps:wsp>
              </a:graphicData></a:graphic>
            </wp:anchor></w:drawing>
          </mc:Choice>
          <mc:Fallback><w:pict><v:shape o:gfxdata="not-needed"><v:textbox>
            <w:txbxContent><w:p><w:fldSimple w:instr="PAGE"/></w:p></w:txbxContent>
          </v:textbox></v:shape></w:pict></mc:Fallback>
        </mc:AlternateContent>"""))
    properties = _capture(doc, ["body"], project)
    assert "gfxdata" not in json.dumps(properties)
    result = _apply(["body"], project, properties)
    footer = result.sections[0].footer._element
    assert footer.xpath(".//wp:anchor/wp:positionH/wp:posOffset/text()") == ["1234"]
    assert footer.xpath(".//w:instrText/text()") == [" PAGE "]
    assert footer.xpath(".//w:pict//w:fldSimple/@w:instr") == ["PAGE"]


def test_reorder_and_delete_do_not_link_unrelated_footers():
    names = ["blank", "initial", "inherited", "own"]
    project = _project(names)
    doc = Document()
    chapter = doc.add_section()
    chapter.footer.is_linked_to_previous = False
    chapter.footer.paragraphs[0].text = "А"
    doc.add_section()
    own = doc.add_section()
    own.footer.is_linked_to_previous = False
    own.footer.paragraphs[0].text = "Б"
    properties = _capture(doc, names, project)
    del project.layout.page_layouts["initial"]
    result = _apply(["own", "blank", "inherited"], project, properties)
    assert [s.footer.paragraphs[0].text for s in result.sections] == ["Б", "", "А"]


def test_updated_and_new_layout_uses_its_current_footer():
    names = ["one", "two"]
    project = _project(names)
    doc = Document()
    doc.settings.odd_and_even_pages_header_footer = True
    doc.sections[0].footer.paragraphs[0].text = "Исходный"
    doc.add_section()
    properties = _capture(doc, names, project)
    project.layout.page_layouts["one"] = PageLayout(footer_text="Обновлённый", page_number={"show": False})
    project.layout.page_layouts["new"] = PageLayout(footer_text="Новый", page_number={"show": False})
    result = _apply(["one", "new", "two"], project, properties)
    assert [s.footer.paragraphs[0].text for s in result.sections] == ["Обновлённый", "Новый", "Исходный"]
    assert result.sections[1].even_page_footer.paragraphs[0].text == "Новый"


def test_incompatible_content_warns_and_falls_back_to_yaml():
    doc = Document()
    doc.sections[0].footer.paragraphs[0]._p.append(OxmlElement("w:object"))
    project = _project(["example"])
    warnings = []
    properties = capture_pages(doc, ["example"], project, warnings)
    assert warnings and not properties["stories"]
    result = _apply(["example"], project, properties)
    assert result.sections[0].footer._element.xpath(".//w:instrText/text()") == [" PAGE "]


@pytest.mark.parametrize("element", [
    '<w:fldSimple w:instr="DATE"/>', '<w:instrText>OTHER</w:instrText>', '<w:object/>',
    '<w:hyperlink r:id="rId1"/>', '<w:t r:link="rId2"/>', '<w:sectPr/>', '<w:body/>',
])
def test_reject_unsupported_story_markup(element):
    doc = Document()
    doc.sections[0].footer.paragraphs[0].text = "A"
    props = _capture(doc, ["body"], _project(["body"]))
    props["stories"][0]["fragment"] = f'<w:ftr {nsdecls("w", "r")}><w:p>{element}</w:p></w:ftr>'
    with pytest.raises(LmdError):
        validate_pages(props)


def test_reject_invalid_reference_or_nonsection_child():
    props = _capture(Document(), ["a"], _project(["a"]))
    zone = props["zones"][0]
    zone["references"] = {"header/even": 2}
    with pytest.raises(LmdError):
        validate_pages(props)
    zone["references"] = {}
    zone["section"][2].append(["p", {}, []])
    with pytest.raises(LmdError):
        validate_pages(props)
