"""Import Word's table and cell border properties, then inspect the rebuilt XML."""

import pytest
import yaml
from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt
from pydantic import ValidationError

import lmd
from lmd.models.table import TableData


def _word(tag, **attrs):
    node = OxmlElement(f"w:{tag}")
    for key, value in attrs.items():
        node.set(qn(f"w:{key}"), str(value))
    return node


def _import(doc, tmp_path):
    source = tmp_path / "original.docx"
    doc.save(source)
    return lmd.load_project(lmd.import_docx(source, tmp_path / "project"))


@pytest.mark.parametrize("indent", [353, -142])
def test_table_and_cell_borders_indent_and_role(tmp_path, indent):
    doc = Document()
    table = doc.add_table(rows=2, cols=2)
    props = table._tbl.tblPr
    props.insert_element_before(_word("tblInd", type="dxa", w=indent), "w:tblLook")
    grid = _word("tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        grid.append(_word(edge, val="single", sz=6, color="426182"))
    props.insert_element_before(grid, "w:tblLook")
    for row, edge in [(0, "bottom"), (1, "top")]:
        borders = _word("tcBorders")
        borders.append(_word(edge, val="nil"))
        table.cell(row, 0)._tc.get_or_add_tcPr().append(borders)
    style = doc.styles.add_style("Сумма", WD_STYLE_TYPE.PARAGRAPH)
    style.base_style = doc.styles["Normal"]
    style.font.size = Pt(16)
    style.font.name = "Georgia"
    style.font.bold = True
    paragraph = table.cell(1, 1).paragraphs[0]
    paragraph.style = style
    paragraph.add_run("Итого")
    paragraph.paragraph_format.left_indent = Cm(0.6)

    project = _import(doc, tmp_path)
    data, = project.tables.values()
    assert data.border_width_pt == 0.75
    assert data.border_color_hex == "426182"
    assert Cm(data.indent_cm).twips == indent
    assert data.rows[0][0].hidden_borders == ["bottom"]
    assert data.rows[1][0].hidden_borders == ["top"]
    assert data.rows[0][1].role is None
    role = data.rows[1][1].role
    assert role and project.layout.block_rules[role].size_pt == 16
    rebuilt, = Document(lmd.build(project, tmp_path / "result.docx")).tables
    assert rebuilt._tbl.xpath("./w:tblPr/w:tblInd/@w:w") == [str(indent)]
    assert rebuilt._tbl.xpath("./w:tblPr/w:tblBorders/*/@w:sz") == ["6"] * 6
    assert rebuilt._tbl.xpath("./w:tblPr/w:tblBorders/*/@w:color") == ["426182"] * 6
    assert rebuilt._tbl.xpath(".//w:tcBorders/*/@w:val") == ["nil", "nil"]
    assert rebuilt.cell(0, 0)._tc.xpath("./w:tcPr/w:tcBorders/w:bottom")
    assert rebuilt.cell(1, 0)._tc.xpath("./w:tcPr/w:tcBorders/w:top")
    restored = rebuilt.cell(1, 1).paragraphs[0].style
    assert restored.font.bold and restored.font.name == "Georgia"
    assert restored.paragraph_format.left_indent.twips == Cm(0.6).twips

    project.manifest.cells[0].role = "caption"
    override, = Document(lmd.build(project, tmp_path / "override.docx")).tables
    assert override.cell(1, 1).paragraphs[0].style.name == "LMD caption"


def test_borderless_table_and_inherited_grid(tmp_path):
    doc = Document()
    doc.add_table(rows=1, cols=1)
    doc.add_table(rows=1, cols=1, style="Table Grid")
    project = _import(doc, tmp_path)
    plain, inherited = project.tables.values()
    assert plain.border_width_pt == 0
    assert inherited.border_width_pt == 0.5 and inherited.border_color_hex == "auto"
    plain, grid = Document(lmd.build(project, tmp_path / "result.docx")).tables
    assert plain._tbl.xpath("./w:tblPr/w:tblBorders/*/@w:val") == ["nil"] * 6
    assert grid._tbl.xpath("./w:tblPr/w:tblBorders/*/@w:val") == ["single"] * 6


def test_hidden_edges_of_vertical_span(tmp_path):
    doc = Document()
    table = doc.add_table(rows=2, cols=1, style="Table Grid")
    table.cell(0, 0).merge(table.cell(1, 0)).text = "Общее"
    for row, edge in zip(table.rows, ["top", "bottom"], strict=True):
        hidden = _word("tcBorders")
        hidden.append(_word(edge, val="none"))
        hidden.append(_word("start", val="nil"))
        row._tr.tc_lst[0].get_or_add_tcPr().append(hidden)
    project = _import(doc, tmp_path)
    data, = project.tables.values()
    assert set(data.rows[0][0].hidden_borders) == {"top", "bottom", "left"}
    restored, = Document(lmd.build(project, tmp_path / "result.docx")).tables
    first, second = restored.rows
    assert first._tr.xpath(".//w:tcBorders/w:top/@w:val") == ["nil"]
    assert second._tr.xpath(".//w:tcBorders/w:bottom/@w:val") == ["nil"]
    assert restored._tbl.xpath(".//w:tcBorders/w:left/@w:val") == ["nil", "nil"]


@pytest.mark.parametrize("overrides", [
    {"border_width_pt": -1}, {"border_width_pt": 13}, {"border_color_hex": "blue"},
    {"rows": [[{"text": "A", "hidden_borders": ["diagonal"]}]]},
    {"rows": [[{"text": "A", "role": " "}]]},
])
def test_invalid_border_properties(overrides):
    with pytest.raises(ValidationError):
        TableData.model_validate({"rows": [["A"]], **overrides})


def test_unknown_entry_role_reports_cell_and_coordinates(tmp_path):
    (tmp_path / "layout.yaml").write_text("schema_version: 1\nextends: gost_basic\n", encoding="utf-8")
    table = {
        "id": "totals", "type": "table", "headers": ["A", "B"],
        "rows": [[1, {"text": 2, "role": "unknown_format"}]],
    }
    (tmp_path / "manifest.yaml").write_text(
        yaml.safe_dump({"schema_version": 1, "cells": [table]}), encoding="utf-8"
    )
    with pytest.raises(lmd.LmdError, match=r"totals.*unknown_format.*2.*2"):
        lmd.load_project(tmp_path)
