"""Table format overlays are independent of cell text and the project's paragraph styles."""

import json
from io import BytesIO

import pytest
from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_ROW_HEIGHT_RULE, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

import lmd
from lmd.errors import LmdError
from lmd.math_latex import to_omml
from lmd.table_properties import (
    apply_paragraph_breaks, apply_table, capture_paragraph_breaks, capture_table,
    validate_paragraph_breaks, validate_table_properties,
)


def _word(tag, **attributes):
    element = OxmlElement("w:" + tag)
    for key, value in attributes.items():
        element.set(qn("w:" + key), str(value))
    return element


def _table():
    doc = Document()
    table = doc.add_table(rows=3, cols=3)
    table.cell(0, 0).merge(table.cell(1, 1))
    return doc, table


def _original():
    _, table = _table()
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.RIGHT
    table.autofit = False
    table.columns[0].width = Cm(2.35)
    table.columns[1].width = Cm(3.25)
    table.rows[0].height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
    table.rows[0].height = Pt(17.25)
    table.rows[1].height = Pt(11.15)
    table.rows[0]._tr.get_or_add_trPr().append(_word("tblHeader"))
    table.rows[2]._tr.insert(0, _word("tblPrEx"))
    table.rows[2]._tr[0].append(_word("tblCellSpacing", type="dxa", w=80))
    table.rows[2]._tr.get_or_add_trPr().append(_word("cantSplit"))
    cell = table.cell(0, 0)
    cell.text = "Пропустить исходный текст"
    props = cell._tc.get_or_add_tcPr()
    borders = _word("tcBorders")
    borders.append(_word("bottom", val="double", sz=20, color="123456", space=3))
    borders.append(_word("right", val="nil"))
    props.append(borders)
    props.append(_word("shd", val="clear", fill="E2C233"))
    margins = _word("tcMar")
    margins.append(_word("left", w=55, type="dxa"))
    margins.append(_word("right", w=44, type="dxa"))
    props.append(margins)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.BOTTOM
    return table


def _properties(table):
    def signature(node):
        return node.tag, dict(node.attrib), [signature(n) for n in node]
    return [signature(n) for n in table._tbl.xpath(
        "./w:tblPr | ./w:tblGrid | ./w:tr/w:tblPrEx | ./w:tr/w:trPr | ./w:tr/w:tc/w:tcPr"
    )]


def test_properties_roundtrip_without_paragraph_contents():
    doc, generated = _table()
    source = _original()
    initial = _properties(generated)
    encoded = json.dumps(capture_table(source, generated), ensure_ascii=False)
    assert "Пропустить" not in encoded and "<w:" not in encoded
    assert initial == _properties(generated)
    generated.cell(0, 0).text = "Новый текст"
    paragraph = generated.cell(0, 0).paragraphs[0]
    paragraph.style = "Heading 1"
    settings = json.loads(encoded)
    validate_table_properties(settings)
    apply_table(generated, settings)
    stream = BytesIO()
    doc.save(stream)
    restored, = Document(stream).tables
    assert _properties(restored) == _properties(source)
    assert restored.cell(1, 1).text == "Новый текст"
    assert restored.cell(0, 0).paragraphs[0].style.name == "Heading 1"
    assert restored.rows[2]._tr[0].tag == qn("w:tblPrEx")
    assert restored.rows[2]._tr[1].tag == qn("w:trPr")


@pytest.mark.parametrize("change", ["row", "merge", "align", "height", "width", "header", "cell"])
def test_new_yaml_settings_take_precedence(change):
    _, table = _table()
    properties = capture_table(_original(), table)
    if change == "row":
        table.add_row()
    elif change == "merge":
        table.cell(2, 0).merge(table.cell(2, 1))
    elif change == "align":
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
    elif change == "height":
        table.rows[1].height = Pt(18)
    elif change == "width":
        table.columns[1].width = Cm(4.2)
    elif change == "header":
        table.rows[0]._tr.get_or_add_trPr().append(_word("tblHeader"))
    else:
        table.cell(0, 0).vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP
    before = table._tbl.xml
    apply_table(table, properties)
    assert table._tbl.xml == before


def test_unsupported_source_data_do_not_enter_the_properties():
    _, generated = _table()
    source = _original()
    props = source.cell(0, 0)._tc.get_or_add_tcPr()
    props.append(_word("drawing"))
    props.append(_word("fldSimple", instr="PAGE"))
    props.append(_word("hyperlink"))
    props.append(_word("t"))
    props[-1].text = "DO_NOT_COPY"
    props.find(qn("w:tcW")).set(qn("r:id"), "DO_NOT_COPY")
    serialized = json.dumps(capture_table(source, generated))
    for word in ("drawing", "hyperlink", "fldSimple", "DO_NOT_COPY"):
        assert word not in serialized


@pytest.mark.parametrize("invalid", [
    ["drawing", {}], ["hyperlink", {}], ["fldSimple", {"instr": "PAGE"}],
    ["t", {}], ["rPr", {}], ["tblW", {"r:id": "rId1"}], ["tblW", {"w": "<data/>"}],
    ["tblBorders", {}, [["top", {"src": "invalid"}]]], ["tblBorders", {}, [["p", {}]]],
    ["tblLayout", {"type": 33}], ["tblW", {"w": "wide"}], ["tblLook", []], [[], {}], [], {}, None,
])
def test_validate_whole_property_set_before_mutating(invalid):
    _, table = _table()
    properties = capture_table(_original(), table)
    properties["changes"][0][2].append(invalid)
    before = table._tbl.xml
    with pytest.raises(LmdError):
        validate_table_properties(properties)
    with pytest.raises(LmdError):
        apply_table(table, properties)
    assert table._tbl.xml == before


def test_unchanged_or_incompatible_grid_is_a_noop():
    _, table = _table()
    assert capture_table(table, table) == {}
    assert capture_table(Document().add_table(rows=1, cols=1), table) == {}
    before = table._tbl.xml
    apply_table(table, {})
    assert table._tbl.xml == before


def _paragraphs():
    _, original = _table()
    _, generated = _table()
    cell = original.cell(1, 2)
    cell.text = "Север\nЮг"
    cell.add_paragraph("")
    cell.add_paragraph("Запад\nВосток")
    generated.cell(1, 2).text = cell.text
    return original, generated


def test_physical_indexes_distinguish_manual_breaks_from_paragraphs_and_keep_style():
    original, generated = _paragraphs()
    before = generated._tbl.xml
    properties = capture_paragraph_breaks(original, generated)
    assert generated._tbl.xml == before
    assert properties["cells"] == [[3, 4, [1, 2]]]
    encoded = json.dumps(properties, ensure_ascii=False)
    assert "Север" not in encoded
    settings = json.loads(encoded)
    validate_paragraph_breaks(settings)
    target = generated.cell(1, 2)
    base = target.paragraphs[0]
    base.style = "Heading 2"
    base.paragraph_format.left_indent = Pt(7)
    base.runs[0].text = "Север\nЮг\n\nЮго-запад\nВосток"
    base.runs[0].bold = True
    base.add_run("\tИтог").italic = True
    apply_paragraph_breaks(generated, settings)
    first, blank, last = target.paragraphs
    assert [p.text for p in target.paragraphs] == ["Север\nЮг", "", "Юго-запад\nВосток\tИтог"]
    assert all(p.style.name == "Heading 2" and p.paragraph_format.left_indent == Pt(7) for p in target.paragraphs)
    assert first.runs[0].bold and last.runs[0].bold and last.runs[1].italic
    assert not blank.runs
    before = generated._tbl.xml
    apply_paragraph_breaks(generated, settings)
    assert generated._tbl.xml == before


def test_mixed_equations_and_leading_and_trailing_empty_paragraphs():
    original = Document().add_table(1, 1)
    cell = original.cell(0, 0)
    cell.add_paragraph("Один")._p.append(to_omml("x"))
    cell.add_paragraph()._p.append(to_omml("y"))
    cell.add_paragraph()
    generated = Document().add_table(1, 1)
    paragraph = generated.cell(0, 0).paragraphs[0]
    paragraph.add_run("\nОдин")
    paragraph._p.append(to_omml("x"))
    paragraph.add_run("\n")
    paragraph._p.append(to_omml("y"))
    paragraph.add_run("\n")
    props = capture_paragraph_breaks(original, generated)
    apply_paragraph_breaks(generated, props)
    first, second, third, last = generated.cell(0, 0).paragraphs
    assert not first.text and not last.text and second.text == "Один"
    assert second._p.xpath(".//m:t/text()") == ["x"]
    assert third._p.xpath(".//m:t/text()") == ["y"]


def test_changed_break_count_ignores_only_the_edited_cell():
    original, generated = _paragraphs()
    original.cell(0, 2).text = "Раз"
    original.cell(0, 2).add_paragraph("Два")
    generated.cell(0, 2).text = "Раз\nДва"
    props = capture_paragraph_breaks(original, generated)
    generated.cell(1, 2).text = "А\nБ"
    apply_paragraph_breaks(generated, props)
    assert [p.text for p in generated.cell(0, 2).paragraphs] == ["Раз", "Два"]
    assert [p.text for p in generated.cell(1, 2).paragraphs] == ["А\nБ"]


@pytest.mark.parametrize("change", ["merge", "rows", "object", "column_break"])
def test_incompatible_table_or_run_is_left_untouched(change):
    original, generated = _paragraphs()
    props = capture_paragraph_breaks(original, generated)
    paragraph = generated.cell(1, 2).paragraphs[0]
    if change == "merge":
        generated.cell(2, 0).merge(generated.cell(2, 1))
    elif change == "rows":
        generated.add_row()
    elif change == "object":
        paragraph.runs[0]._r.append(_word("drawing"))
    else:
        paragraph._p.xpath("./w:r/w:br")[0].set(qn("w:type"), "column")
    before = generated._tbl.xml
    assert capture_paragraph_breaks(original, generated) == {}
    apply_paragraph_breaks(generated, props)
    assert generated._tbl.xml == before


@pytest.mark.parametrize("bad", [
    [3, 1, [0]], [9, 2, [1]], [4, True, [0]], [4, 1, [True]], [4, 1, [-1]], [4, 1, [1]],
    [4, 2, []], [4, 2, [1, 0]], [4, 2, [0, 0]], [4, 2, "text"], None,
])
def test_reject_invalid_paragraph_map_before_splitting_first_cell(bad):
    original, generated = _paragraphs()
    props = capture_paragraph_breaks(original, generated)
    props["cells"].append(bad)
    before = generated._tbl.xml
    with pytest.raises(LmdError):
        validate_paragraph_breaks(props)
    with pytest.raises(LmdError):
        apply_paragraph_breaks(generated, props)
    assert generated._tbl.xml == before


def test_portable_rebuild_restores_different_paragraph_styles_after_edit(tmp_path):
    source = Document()
    cell = source.add_table(1, 1).cell(0, 0)
    first = cell.paragraphs[0]
    first.alignment = WD_ALIGN_PARAGRAPH.LEFT
    first.add_run("Слева\nвторая строка").bold = True
    last = cell.add_paragraph()
    last.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    last.paragraph_format.space_before = Pt(7.5)
    last.add_run("Справа").italic = True
    source.save(tmp_path / "source.docx")
    preserved = lmd.import_docx(tmp_path / "source.docx", tmp_path / "exact.lmd", preserve_word=True)
    portable = lmd.make_portable(preserved, tmp_path / "portable")
    data, = portable.glob("cells/*.yaml")
    data.write_text(data.read_text(encoding="utf-8").replace("Справа", "Правка"), encoding="utf-8")
    result = Document(lmd.build(portable, tmp_path / "result.docx"))
    left, right = result.tables[0].cell(0, 0).paragraphs
    assert left.text == "Слева\nвторая строка" and left.runs[0].bold
    assert left.alignment == WD_ALIGN_PARAGRAPH.LEFT
    assert right.text == "Правка" and right.runs[0].italic
    assert right.alignment == WD_ALIGN_PARAGRAPH.RIGHT
    assert right.paragraph_format.space_before == Pt(7.5)
