"""Inspect the saved Word document so these tests also cover style inheritance."""

from pathlib import Path

import pytest
import yaml
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt

from lmd.errors import LmdError


def render(tmp_path: Path, markdown: str, **overrides):
    from lmd import build

    cell = {"id": "intro", "type": "text", "content": markdown, **overrides}
    (tmp_path / "manifest.yaml").write_text(
        yaml.safe_dump({"schema_version": 1, "cells": [cell]}), encoding="utf-8"
    )
    (tmp_path / "layout.yaml").write_text(
        """schema_version: 1
extends: presets/gost_basic.yaml
block_rules:
  h1: {size_pt: 23}
  h2: {size_pt: 21}
  h3: {size_pt: 19}
  code: {font: Consolas, size_pt: 11}
  quote: {italic: true}
  special: {font: Arial, size_pt: 17}
""",
        encoding="utf-8",
    )
    return Document(build(tmp_path, tmp_path / "report.docx"))


def test_headings_quote_and_code(tmp_path):
    doc = render(
        tmp_path,
        "# Раздел\n\n## Подраздел\n\n### Пункт\n\n#### Детали\n\n"
        "> Цитата\n\n~~~python\nif x:\n    **y**\n~~~\n\n    indented",
    )
    h1, h2, h3, h4, quote, fence, indented = doc.paragraphs
    assert [h.style.font.size.pt for h in [h1, h2, h3, h4]] == [23, 21, 19, 19]
    assert h1.text == "Раздел"
    assert quote.text == "Цитата" and quote.style.font.italic
    assert fence.text == "if x:\n    **y**"
    assert fence.style.font.name == "Consolas"
    assert indented.text == "indented" and indented.style == fence.style


def test_inline_inherits_outer_emphasis_and_cell_role(tmp_path):
    doc = render(
        tmp_path,
        "# Заголовок\n\nСтрока\nпродолжается  \n**Жирный *курсив* и `код`** [ссылка](page.md)",
        role="special",
    )
    heading, text = doc.paragraphs
    assert heading.style == text.style
    assert text.style.font.name == "Arial" and text.style.font.size == Pt(17)
    assert text.text == "Строка продолжается\nЖирный курсив и код ссылка"
    runs = {run.text: run for run in text.runs}
    assert runs["курсив"].bold and runs["курсив"].italic
    assert runs["код"].bold and not runs["код"].italic
    assert runs["код"].font.name == "Consolas"
    assert runs["код"].font.size == Pt(11)


def test_nested_lists_use_native_word_numbering(tmp_path):
    doc = render(tmp_path, "4. A\n   - B\n   - C\n\n     More\n\n5. D\n\nEnd\n\n1. E")
    a, b, c, more, d, end, e = doc.paragraphs
    assert [p.text for p in doc.paragraphs] == ["A", "B", "C", "More", "D", "End", "E"]
    numbers = [p._p.pPr.numPr for p in (a, b, c, d, e)]
    assert [n.ilvl.val for n in numbers] == [0, 1, 1, 0, 0]
    first, nested, same_nested, same_first, other = [n.numId.val for n in numbers]
    assert first == same_first and nested == same_nested
    assert len({first, nested, other}) == 3
    assert more._p.pPr.numPr is None and end._p.pPr.numPr is None
    assert more.paragraph_format.left_indent == c.paragraph_format.left_indent

    numbering = doc.part.numbering_part.element
    for num_id, level, kind, start in (
        (first, 0, "decimal", "4"), (nested, 1, "bullet", None), (other, 0, "decimal", "1")
    ):
        num = numbering.num_having_numId(num_id)
        abstract = num.abstractNumId.val
        path = f'./w:abstractNum[@w:abstractNumId="{abstract}"]/w:lvl[@w:ilvl="{level}"]'
        assert numbering.xpath(f"{path}/w:numFmt/@w:val") == [kind]
        if start:
            override = num.xpath(f'./w:lvlOverride[@w:ilvl="{level}"]/w:startOverride/@w:val')
            assert (override or numbering.xpath(f"{path}/w:start/@w:val")) == [start]


def test_markdown_table_alignment_and_inline_styles(tmp_path):
    doc = render(
        tmp_path,
        "| *A* | B | C |\n| :--- | :---: | ---: |\n| **x** | y\\|z | `42` |\n\nTail",
    )
    (table,) = doc.tables
    assert table.cell(0, 0).paragraphs[0].runs[0].italic
    x, y, z = [cell.paragraphs[0] for cell in table.rows[1].cells]
    assert [p.alignment for p in (x, y, z)] == [
        WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.RIGHT
    ]
    assert x.runs[0].bold and y.text == "y|z" and z.runs[0].font.name == "Consolas"
    assert [p.text for p in doc.paragraphs] == ["Tail"]


def test_markdown_table_exceeding_word_limit_reports_cell_id(tmp_path):
    header = "| A " * 64 + "|"
    separator = "|---" * 64 + "|"
    with pytest.raises(LmdError, match="intro.*64.*63"):
        render(tmp_path, f"{header}\n{separator}")
