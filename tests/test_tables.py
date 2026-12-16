import json

import pytest
import yaml
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Mm
from pydantic import ValidationError

from lmd.models.manifest import TableCell
from lmd.models.table import TableData


def test_structured_table_positions():
    table = TableData.model_validate(
        {
            "headers": [
                [{"text": "Имя", "rowspan": 2}, {"text": "Баллы", "colspan": 2}],
                ["I", "II"],
            ],
            "rows": [
                ["А", {"text": 10, "rowspan": 2, "colspan": 2}],
                ["Б"],
                ["В", None, {"text": 0.5, "align": "right"}],
            ],
            "column_alignments": ["left", "right", "right"],
            "col_widths_percent": [50, 25, 25],
        }
    )
    assert table.column_count == 3
    assert table.col_aligns == ["left", "right", "right"]
    assert [(r, c, item.text) for r, c, item in table.placements()] == [
        (0, 0, "Имя"), (0, 1, "Баллы"), (1, 1, "I"), (1, 2, "II"),
        (2, 0, "А"), (2, 1, 10), (3, 0, "Б"), (4, 0, "В"),
        (4, 1, None), (4, 2, 0.5),
    ]


@pytest.mark.parametrize(
    "data, error",
    [
        ({"rows": []}, "rows"),
        ({"rows": [[]]}, "Word"),
        ({"rows": [[{"text": 1, "colspan": 64}]]}, "Word"),
        ({"rows": [[1, 2], [3]]}, r"rows\[1\]"),
        ({"headers": [1], "rows": [[1, 2]]}, r"rows\[0\]"),
        ({"headers": [{"text": 1, "rowspan": 2}], "rows": [[1]]}, "rowspan"),
        ({"rows": [[{"text": 1, "rowspan": 2}]]}, "rowspan"),
        ({"rows": [[{"text": 1, "colspan": 0}]]}, "colspan"),
        ({"rows": [[{"text": 1, "rowspan": "2"}], []]}, "rowspan"),
        ({"rows": [[{"text": 1, "rowspan": True}]]}, "rowspan"),
        ({"rows": [[{"text": 1, "colspn": 1}]]}, "colspn"),
        (
            {"rows": [[1, {"text": 2, "rowspan": 2}, 3], [{"text": 4, "colspan": 2}]]},
            "пересекает",
        ),
        ({"rows": [[1, 2]], "col_widths_percent": [70, 20]}, "100"),
        ({"rows": [[1, 2]], "col_widths_percent": [100]}, "col_widths_percent"),
        ({"rows": [[1, 2]], "col_widths_percent": [0, 100]}, "col_widths_percent"),
        ({"rows": [[1, 2]], "col_aligns": ["center"]}, "col_aligns"),
        ({"rows": [[1]], "col_aligns": ["centre"]}, "col_aligns"),
    ],
)
def test_invalid_table(data, error):
    with pytest.raises(ValidationError, match=error):
        TableData.model_validate(data)


def test_inline_table_accepts_short_header_and_covered_row():
    raw = {"headers": ["Имя"], "rows": [[{"text": "A", "rowspan": 2}], []]}
    cell = TableCell.model_validate({"type": "table", "id": "t", **raw})
    assert cell.data == TableData.model_validate(raw)
    assert cell.data.headers[0][0].text == "Имя"
    with pytest.raises(ValidationError, match="source"):
        TableCell(type="table", id="t", source="cells/t.yaml", data=cell.data)


def test_docx_json_table_in_two_sections(tmp_path):
    from lmd import build

    (tmp_path / "cells").mkdir()
    source = "cells/data.json"
    data = {
        "headers": [
            [{"text": "Отдел", "rowspan": 2}, {"text": "Период", "colspan": 2}],
            ["Январь", "Февраль"],
        ],
        "rows": [
            ["А", {"text": "Закрыто", "rowspan": 2, "colspan": 2, "align": "center"}],
            ["Б"],
            ["В", 100, 110],
        ],
        "col_widths_percent": [40, 30, 30],
        "col_aligns": ["left", "right", "right"],
    }
    (tmp_path / source).write_text(json.dumps(data), encoding="utf-8")
    manifest = {
        "schema_version": 1,
        "meta": {"title": "План"},
        "default_page_layout": "default",
        "cells": [
            {
                "type": "table",
                "id": "a4",
                "source": source,
                "repeat_header": True,
                "caption": "План",
            },
            {
                "type": "table",
                "id": "a3",
                "source": source,
                "page_layout": "wide",
                "repeat_header": False,
                "caption": "Итоги",
                "role": "totals",
            },
        ],
    }
    layout = {
        "schema_version": 1,
        "extends": "presets/gost_basic.yaml",
        "block_rules": {"totals": {"size_pt": 12, "italic": True}},
        "captions": {"table": {"position": "below", "template": "Табл. {index}. {title}"}},
        "page_layouts": {
            key: {
                "size": size, "orientation": orientation,
                "margins_mm": {"top": 20, "bottom": 20, "left": 18, "right": 22},
            }
            for key, size, orientation in [
                ("default", "A4", "portrait"), ("wide", "A3", "landscape")
            ]
        },
    }
    for name, mapping in [("layout", layout), ("manifest", manifest)]:
        (tmp_path / f"{name}.yaml").write_text(yaml.safe_dump(mapping), encoding="utf-8")

    doc = Document(build(tmp_path, tmp_path / "output.docx"))
    assert len(doc.tables) == 2
    captions = [p for p in doc.paragraphs if p.text]
    assert [p.text for p in captions] == ["Табл. 1. План", "Табл. 2. Итоги"]
    for table, caption in zip(doc.tables, captions, strict=True):
        assert table._tbl.getnext() is caption._p
    assert doc.tables[0].cell(0, 0).paragraphs[0].style.name == "LMD table_header"
    assert doc.tables[0].cell(2, 0).paragraphs[0].style.name == "LMD table_cell"
    assert doc.tables[1].cell(0, 0).paragraphs[0].style.name == "LMD totals"
    assert doc.tables[1].cell(2, 0).paragraphs[0].style.name == "LMD totals"
    for table, width, repeat_count in zip(doc.tables, [170, 380], [2, 0], strict=True):
        assert len(table._tbl.xpath("./w:tr/w:trPr/w:tblHeader")) == repeat_count
        assert table._tbl.xpath("./w:tblPr/w:tblBorders")
        assert table._tbl.xpath(".//w:shd")
        assert table.autofit is False
        widths = [column.width.twips for column in table.columns]
        assert sum(widths) == pytest.approx(Mm(width).twips, abs=2)
        assert widths[0] == pytest.approx(Mm(width * 0.4).twips, abs=1)
        assert table.cell(2, 1).width.twips == sum(widths[1:])
        assert table.cell(3, 2).text == "Закрыто"
        assert table.cell(2, 1).paragraphs[0].alignment == WD_ALIGN_PARAGRAPH.CENTER
        assert table.cell(4, 2).paragraphs[0].alignment == WD_ALIGN_PARAGRAPH.RIGHT
