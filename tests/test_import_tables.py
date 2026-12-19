from pathlib import Path

import pytest
import yaml
from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Cm
from pydantic import ValidationError

from lmd import build
from lmd.importer.tables import read_table
from lmd.models.table import TableData
from lmd.renderer.oxml_utils import repeat_header, shade_cell


def _render(tmp_path, data, repeat=True):
    manifest = {
        "schema_version": 1,
        "cells": [{"type": "table", "id": "t", "repeat_header": repeat, **data}],
    }
    (tmp_path / "layout.yaml").write_text(
        "schema_version: 1\nextends: presets/gost_basic.yaml\n", encoding="utf-8"
    )
    (tmp_path / "manifest.yaml").write_text(yaml.safe_dump(manifest), encoding="utf-8")
    return Document(build(tmp_path, tmp_path / "table.docx")).tables[0]


def test_import_sample_table(tmp_path):
    root = Path(__file__).resolve().parents[1] / "examples" / "sample_report"
    table = Document(build(root, tmp_path / "sample.docx")).tables[0]
    warnings = []
    data, repeat = read_table(table, warnings)
    assert repeat and not warnings
    assert len(data.headers) == 2 and len(data.rows) == 7
    assert data.headers[0][0].rowspan == 2 and data.headers[0][2].colspan == 4
    assert data.rows[0][0].rowspan == 2 and data.rows[-1][0].colspan == 2
    assert data.rows[-1][-1].text == "6030"
    assert data.col_widths_percent[:3] == pytest.approx([13, 18, 8], abs=0.01)
    assert sum(data.col_widths_percent) == pytest.approx(100)


def test_import_plain_table_merge_direct_formatting_and_width(tmp_path):
    table = Document().add_table(rows=2, cols=3)
    table.alignment = WD_TABLE_ALIGNMENT.RIGHT
    for column, cm in zip(table.columns, [3, 3, 6], strict=True):
        column.width = Cm(cm)
    merged = table.cell(0, 0).merge(table.cell(1, 1))
    merged.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.BOTTOM
    shade_cell(merged, "AABBCC")
    p = merged.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("Текст")
    run.bold, run.italic, run.underline = True, False, True
    table.cell(0, 2).text = "1"
    table.cell(1, 2).text = "2"
    warnings = []
    data, repeat = read_table(table, warnings)
    assert not warnings and not repeat and not data.headers
    assert data.align == "right" and data.width_cm == pytest.approx(12, abs=0.01)
    assert data.col_widths_percent == pytest.approx([25, 25, 50], abs=0.01)
    assert len(data.rows[1]) == 1 and data.rows[1][0].text == "2"
    entry = data.rows[0][0]
    assert entry.rowspan == entry.colspan == 2
    assert entry.bold and entry.italic is False and entry.underline
    assert entry.background_hex == "AABBCC" and entry.vertical_align == "bottom"
    assert entry.align == "center"

    rebuilt = _render(tmp_path, data.model_dump(exclude_defaults=True), repeat)
    assert rebuilt.alignment == WD_TABLE_ALIGNMENT.RIGHT
    assert sum(c.width.cm for c in rebuilt.columns) == pytest.approx(12, abs=0.01)
    assert rebuilt.cell(1, 1).text == "Текст"
    again, _ = read_table(rebuilt, warnings)
    assert again.rows == data.rows


@pytest.mark.parametrize("repeat", [False, True])
def test_identify_lmd_header_and_preferred_percent_width(tmp_path, repeat):
    table = _render(tmp_path, {
        "headers": [[{"text": "A", "colspan": 2, "background_hex": "auto"}], ["B", "C"]],
        "rows": [["D", "E"]],
        "width_percent": 75,
        "align": "left",
    }, repeat)
    data, repeated = read_table(table, [])
    assert len(data.headers) == 2 and repeated is repeat
    assert data.headers[0][0].background_hex == "auto"
    assert data.width_percent == 75 and data.width_cm is None
    assert sum(c.width.cm for c in table.columns) == pytest.approx(16.5 * 0.75, abs=0.01)


def test_import_nested_and_mixed_formatting():
    table = Document().add_table(rows=1, cols=1)
    repeat_header(table.rows[0])
    cell = table.cell(0, 0)
    cell.text = "A"
    cell.paragraphs[0].add_run("B").italic = True
    nested = cell.add_table(rows=1, cols=2)
    nested.cell(0, 0).text = "C"
    nested.cell(0, 1).text = "D"
    cell.paragraphs[-1].text = "E"
    warnings = []
    data, repeated = read_table(table, warnings)
    assert repeated and not data.rows
    assert data.headers[0][0].text == "AB\nC\tD\nE"
    assert any("Вложенные" in w for w in warnings)
    assert any("начертание" in w for w in warnings)


def test_header_crossing_span_keeps_data():
    table = Document().add_table(rows=2, cols=1)
    repeat_header(table.rows[0])
    table.cell(0, 0).merge(table.cell(1, 0)).text = "A"
    warnings = []
    data, repeated = read_table(table, warnings)
    assert warnings and not repeated and not data.headers
    assert data.rows[0][0].rowspan == 2
    table.rows[0]._tr.xpath("./w:trPr/w:tblHeader")[0].set(qn("w:val"), "0")
    assert not read_table(table, [])[1]


def test_reject_ambiguous_table_width():
    with pytest.raises(ValidationError, match="width_percent"):
        TableData(rows=[["A"]], width_percent=50, width_cm=5)


@pytest.mark.parametrize("remove_grid", [False, True])
def test_cells_supply_missing_grid_widths(remove_grid):
    table = Document().add_table(rows=1, cols=2)
    table.cell(0, 0).width = Cm(4)
    table.cell(0, 1).width = Cm(6)
    if remove_grid:
        table._tbl.remove(table._tbl.tblGrid)
    warnings = []
    data, _ = read_table(table, warnings)
    assert not warnings
    assert data.width_cm == pytest.approx(10, abs=0.01)
    assert data.col_widths_percent == pytest.approx([40, 60], abs=0.01)


def test_non_hex_shading_and_border_color_do_not_break_table_import():
    from docx.oxml import OxmlElement

    table = Document().add_table(rows=1, cols=2)
    table.cell(0, 0).text = "A"
    table.cell(0, 1).text = "B"
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:fill"), "none")
    table.cell(0, 0)._tc.get_or_add_tcPr().append(shd)
    borders = OxmlElement("w:tblBorders")
    top = OxmlElement("w:top")
    top.set(qn("w:val"), "single")
    top.set(qn("w:sz"), "4")
    top.set(qn("w:color"), "accent1")
    borders.append(top)
    table._tbl.tblPr.append(borders)
    data, _ = read_table(table, [])
    assert data.rows[0][0].background_hex is None
    assert data.border_color_hex == "auto"
    assert [c.text for c in data.rows[0]] == ["A", "B"]
