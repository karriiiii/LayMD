"""Native Word numbering, positional styles and paragraph layout across import cycles."""

import pytest
import yaml
from docx import Document
from docx.enum.text import WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

import lmd
from lmd.importer.paragraphs import list_info
from lmd.renderer.oxml_utils import new_list, number_paragraph


def test_heading_numbering_uses_one_word_list_across_sections(tmp_path):
    doc = Document()
    num_id = new_list(doc, True, 1)
    root = doc.part.numbering_part.element
    num = root.num_having_numId(num_id)
    num.add_lvlOverride(0).add_startOverride(3)
    abstract = f'./w:abstractNum[@w:abstractNumId="{num.abstractNumId.val}"]'
    root.xpath(abstract + '/w:lvl[@w:ilvl="1"]/w:lvlText')[0].set(qn("w:val"), "%1.%2.")
    for i, depth in enumerate((0, 1, 1, 0)):
        if i == 2:
            doc.add_section()
        p = doc.add_heading(f"Chapter {i}", depth + 1)
        if i == 2:
            p.paragraph_format.space_before = Pt(23)
        number_paragraph(p, num_id, depth)
        doc.add_paragraph(f"Text {i}")
    src = tmp_path / "before.docx"
    doc.save(src)
    for i in range(2):
        snapshot = lmd.load_project(lmd.import_docx(src))
        cells = [c for c in snapshot.manifest.cells if getattr(c, 'numbering', None)]
        assert [c.numbering.level for c in cells] == [1, 2, 2, 1]
        assert [snapshot.texts[c.id].strip() for c in cells] == [
            "# Chapter 0", "## Chapter 1", "## Chapter 2", "# Chapter 3",
        ]
        levels, = snapshot.layout.numbering.values()
        assert [level.template for level in levels] == ["%1.", "%1.%2."]
        assert levels[0].start == 3
        src = lmd.build(snapshot, tmp_path / f"cycle{i}.docx")
        result = Document(src)
        headings = [p for p in result.paragraphs if p.text.startswith("Chapter")]
        assert len(result.sections) == 2
        assert [list_info(p)[1] for p in headings] == [0, 1, 1, 0]
        assert len({list_info(p)[3] for p in headings}) == 1
        assert [p.style.element.xpath("string(./w:pPr/w:outlineLvl/@w:val)") for p in headings] == [
            "0", "1", "1", "0",
        ]
        assert headings[2].style.paragraph_format.space_before == Pt(23)


def test_continued_markdown_lists(tmp_path):
    doc = Document()
    num_id = new_list(doc, True, 4)
    number_paragraph(doc.add_paragraph("First"), num_id, 0)
    number_paragraph(doc.add_paragraph("Second"), num_id, 0)
    doc.add_section()
    number_paragraph(doc.add_paragraph("Last"), num_id, 0)
    src = tmp_path / "list.docx"
    doc.save(src)
    project = lmd.load_project(lmd.import_docx(src))
    assert [text.strip() for text in project.texts.values()] == ["4. First\n5. Second", "6. Last"]
    result = lmd.render(project)
    assert list_info(result.paragraphs[-1])[2] == 6


def test_inherited_tab_stops_override_and_font_spacing(tmp_path):
    doc = Document()
    stops = doc.styles["Normal"].paragraph_format.tab_stops
    stops.add_tab_stop(Cm(1.25))
    stops.add_tab_stop(Cm(4.5), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
    doc.add_paragraph("intro")
    p = doc.add_paragraph("left\tcenter\tright")
    p.paragraph_format.tab_stops.add_tab_stop(Cm(1.25), WD_TAB_ALIGNMENT.CLEAR)
    p.paragraph_format.tab_stops.add_tab_stop(Cm(3), WD_TAB_ALIGNMENT.CENTER)
    spacing = OxmlElement("w:spacing")
    spacing.set(qn("w:val"), "-7")
    p.runs[0]._r.get_or_add_rPr().append(spacing)
    doc.add_paragraph("end")
    src = tmp_path / "tabs.docx"
    doc.save(src)
    result = Document(lmd.build(lmd.import_docx(src), tmp_path / "rebuilt.docx"))
    first, middle, last = result.paragraphs
    assert middle.text == p.text
    assert first.style == last.style
    assert [t.position.twips for t in first.style.paragraph_format.tab_stops] == [
        Cm(1.25).twips, Cm(4.5).twips,
    ]
    new, inherited = middle.style.paragraph_format.tab_stops
    assert new.position.twips == Cm(3).twips and new.alignment == WD_TAB_ALIGNMENT.CENTER
    assert inherited.position.twips == Cm(4.5).twips and inherited.leader == WD_TAB_LEADER.DOTS
    assert middle.style.element.xpath('./w:rPr/w:spacing/@w:val') == ["-7"]


@pytest.mark.parametrize("values, message", [
    ({"numbering": {"id": "missing"}}, "numbering"),
    ({"numbering": {"id": "chapters", "level": 2}}, "numbering"),
    ({"numbering": {"id": "chapters", "level": 0}}, "numbering"),
    ({"block_roles": [None, "absent"]}, "block_roles"),
    ({"bookmarks": ["same", "same"]}, "same"),
    ({"bookmarks": ["invalid name"]}, "bookmarks"),
])
def test_validate_extra_parameters(tmp_path, values, message):
    manifest = {"schema_version": 1, "cells": [{"type": "text", "id": "a", "content": "# A", **values}]}
    layout = {"schema_version": 1, "extends": "gost", "numbering": {"chapters": [{"template": "%1."}]}}
    (tmp_path / "manifest.yaml").write_text(yaml.safe_dump(manifest), encoding="utf-8")
    (tmp_path / "layout.yaml").write_text(yaml.safe_dump(layout), encoding="utf-8")
    with pytest.raises(lmd.LmdError, match=message):
        lmd.load_project(tmp_path)
