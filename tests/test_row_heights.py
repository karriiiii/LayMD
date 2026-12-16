"""Round-trip Word row heights, including omitted height and rule attributes."""

import pytest
import yaml
from docx import Document
from docx.enum.table import WD_ROW_HEIGHT_RULE
from docx.oxml import OxmlElement
from docx.shared import Pt, Twips
from pydantic import ValidationError

import lmd
from lmd.models.table import TableData


def test_import_heights_with_repeating_header_and_vertical_merge(tmp_path):
    doc = Document()
    table = doc.add_table(rows=6, cols=2)
    table.cell(1, 0).merge(table.cell(2, 0)).text = "Отдел"
    table.rows[0].height = Pt(24)
    table.rows[0].height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
    table.rows[0]._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))
    table.rows[1].height = Twips(271)
    table.rows[2].height = Twips(282)
    table.rows[2].height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
    table.rows[3].height_rule = WD_ROW_HEIGHT_RULE.AUTO
    table.rows[4].height = Twips(0)
    source = tmp_path / "rows.docx"
    doc.save(source)
    project = lmd.load_project(lmd.import_docx(source, tmp_path / "converted"))
    data, = project.tables.values()
    assert len(data.headers) == 1
    assert data.row_heights_pt == [24, 13.55, 14.1, None, 0, None]
    assert data.row_height_rules == ["exact", None, "at_least", "auto", None, None]
    rebuilt, = Document(lmd.build(project, tmp_path / "round_trip.docx")).tables
    for old, new in zip(table.rows, rebuilt.rows, strict=True):
        assert old.height == new.height
        assert old.height_rule == new.height_rule
    assert not rebuilt.rows[-1]._tr.xpath("./w:trPr/w:trHeight")
    assert rebuilt.rows[0]._tr.xpath("./w:trPr/w:tblHeader")


def test_inline_row_heights_without_rules(tmp_path):
    (tmp_path / "layout.yaml").write_text("schema_version: 1\nextends: gost_basic\n", encoding="utf-8")
    table = {
        "id": "t", "type": "table", "headers": ["A"], "rows": [[1], [2]],
        "row_heights_pt": [15, None, 12.75],
    }
    (tmp_path / "manifest.yaml").write_text(
        yaml.safe_dump({"schema_version": 1, "cells": [table]}), encoding="utf-8"
    )
    result, = Document(lmd.build(tmp_path, tmp_path / "rows.docx")).tables
    assert result._tbl.xpath("./w:tr/w:trPr/w:trHeight/@w:val") == ["300", "255"]
    assert not result._tbl.xpath("./w:tr/w:trPr/w:trHeight/@w:hRule")
    assert result.rows[1].height is None


@pytest.mark.parametrize("field, values", [
    ("row_heights_pt", [10]),
    ("row_heights_pt", [10, -1]),
    ("row_heights_pt", [None, "15"]),
    ("row_heights_pt", [10, float("nan")]),
    ("row_height_rules", [None]),
    ("row_height_rules", ["auto", "incorrect"]),
])
def test_invalid_row_heights(field, values):
    with pytest.raises(ValidationError, match=field):
        TableData.model_validate({"headers": ["A"], "rows": [[1]], field: values})
