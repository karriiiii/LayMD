"""Exercise both imports using independent native XML and the public CLI/API."""

from hashlib import sha256
from pathlib import Path
from zipfile import ZipFile

import pytest
import yaml
from docx import Document
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from typer.testing import CliRunner

from lmd import LmdError, build, import_docx, load_project, pack, render, unpack
from lmd.cli import app
from lmd.math_omml import to_latex

EXAMPLE = Path(__file__).resolve().parents[1] / "examples" / "equations"


def project(root, cells, **kwargs):
    data = {"schema_version": 1, "layout": "presets/gost_basic.yaml", "cells": cells, **kwargs}
    (root / "manifest.yaml").write_text(yaml.safe_dump(data, allow_unicode=True), encoding="utf-8")
    return root


def native(body):
    return parse_xml(f'<m:oMath {nsdecls("m", "w")}>{body}</m:oMath>')


def expressions(document):
    return [to_latex(e) for e in document.element.xpath(".//m:oMath")]


@pytest.mark.parametrize("exact", [False, True])
def test_equations_example_docx_archive_rebuild_and_edit(tmp_path, exact):
    source = build(pack(EXAMPLE, tmp_path / "demo.lmd"), tmp_path / "demo.docx")
    original = Document(source)
    notes = []
    lmd = import_docx(source, tmp_path / "imported.lmd", preserve_word=exact, warnings=notes)
    assert not notes
    with ZipFile(lmd) as z:
        assert len([n for n in z.namelist() if n.endswith(".tex")]) == 3
        assert not any(n.endswith(".docx") for n in z.namelist())
    snapshot = load_project(lmd)
    folder = unpack(lmd, tmp_path / "copy")
    lmd.rename(tmp_path / "moved")
    source.rename(tmp_path / "unavailable")
    rebuilt = Document(build(snapshot, tmp_path / "result.docx"))
    assert len(expressions(rebuilt)) == 11
    assert len(rebuilt.element.xpath(".//m:oMathPara")) == 3
    assert len(rebuilt.tables[0]._tbl.xpath(".//m:oMath")) == 5
    assert not rebuilt.inline_shapes
    assert [p.text for p in rebuilt.paragraphs] == [p.text for p in original.paragraphs]
    assert expressions(rebuilt) == expressions(original)
    if exact:
        assert rebuilt.part.blob == original.part.blob
    src = sorted(folder.glob("cells/*.tex"))[0]
    src.write_text(r"\int_0^1{x^2}\,dx", encoding="utf-8")
    table, = folder.glob("cells/*.yaml")
    table.write_text(table.read_text("utf-8").replace("$i=2$", r"$\beta$"), encoding="utf-8")
    edited = Document(build(folder, tmp_path / "edited.docx"))
    before, after = expressions(original), expressions(edited)
    assert [i for i, (a, b) in enumerate(zip(before, after, strict=True)) if a != b] == [2, 4]
    assert after[2].startswith(r"\int") and after[4] == r"\beta"


@pytest.mark.parametrize("exact", [False, True])
def test_word_text_and_repeated_equations_keep_order_on_edit(tmp_path, exact):
    doc = Document()
    p = doc.add_paragraph()
    p.add_run("Стоимость ").bold = True
    p.add_run("$5. До ")
    for suffix in (" и ", " после."):
        p._p.append(native("<m:r><m:t>x</m:t></m:r>"))
        p.add_run(suffix)
    src = tmp_path / "native.docx"
    doc.save(src)
    folder = import_docx(src, tmp_path / "folder", preserve_word=exact)
    source, = folder.glob("cells/*.md")
    md = source.read_text("utf-8")
    assert r"\$5" in md and md.count("$x$") == 2
    source.write_text(md.replace("До", "Слева от").replace("$x$", r"$\frac{1}{2}$", 1)
                      .replace("после", "справа"), encoding="utf-8")
    result = render(load_project(folder))
    p = result.paragraphs[0]
    assert p.runs[0].bold
    assert p._p.xpath(".//w:t/text() | .//m:t/text()")[-5:] == ["1", "2", " и ", "x", " справа."]
    assert p.text.startswith("Стоимость $5. Слева от ")
    assert expressions(result) == [r"\frac{1}{2}", "x"]


def test_foreign_formula_display_with_word_properties_and_left_alignment(tmp_path):
    doc = Document()
    display = parse_xml(f'''<m:oMathPara {nsdecls('m', 'w')}>
        <m:oMathParaPr><m:jc m:val="left"/></m:oMathParaPr>
        <m:oMath><m:rad><m:radPr><m:degHide m:val="1"/><m:ctrlPr><w:rPr><w:b/></w:rPr></m:ctrlPr></m:radPr>
        <m:deg/><m:e><m:r><m:t>α</m:t></m:r></m:e></m:rad></m:oMath></m:oMathPara>''')
    doc.add_paragraph()._p.append(display)
    doc.save(tmp_path / "display.docx")
    folder = import_docx(tmp_path / "display.docx", tmp_path / "folder")
    loaded = load_project(folder)
    cell, = loaded.manifest.cells
    assert cell.type == "formula" and cell.align == "left"
    assert loaded.texts[cell.id] == r"\sqrt{\alpha}"
    assert render(loaded).element.xpath(".//m:oMathParaPr/m:jc/@m:val") == ["left"]


@pytest.mark.parametrize("exact", [True, False])
def test_unrepresentable_equation_is_restored_as_native_xml(tmp_path, exact):
    doc = Document()
    p = doc.add_paragraph("A")
    p._p.append(native("<m:phant><m:e><m:r><m:t>secret</m:t></m:r></m:e></m:phant>"))
    p.add_run("B")
    src = tmp_path / "original.docx"
    doc.save(src)
    notes = []
    folder = import_docx(src, tmp_path / "new", warnings=notes, preserve_word=exact)
    assert any("cells/omml" in note for note in notes)
    data, = folder.glob("cells/omml/*.xml")
    assert sha256(data.read_bytes()).hexdigest() == data.stem
    md, = folder.glob("cells/*.md")
    assert r"\omml{" in md.read_text("utf-8")
    loaded = load_project(pack(folder, tmp_path / "restored.lmd"))
    assert render(loaded).element.xpath(".//m:phant//m:t/text()") == ["secret"]
    data.write_bytes(b"broken")
    with pytest.raises(LmdError, match="формул"):
        load_project(folder)


@pytest.mark.parametrize("xml", [
    '<m:oMath xmlns:m="urn:wrong"/>',
    f'<m:oMath {nsdecls("m", "w")}><w:fldSimple w:instr="PAGE"/></m:oMath>',
    f'<!DOCTYPE math><m:oMath {nsdecls("m")}/>',
    f'<m:oMath {nsdecls("m", "r")}><m:r r:id="id1"/></m:oMath>',
])
def test_native_reference_accepts_only_math(tmp_path, xml):
    folder = tmp_path / "cells/omml"
    folder.mkdir(parents=True)
    digest = sha256(xml.encode()).hexdigest()
    (folder / f"{digest}.xml").write_bytes(xml.encode())
    project(tmp_path, [{"id": "bad", "type": "formula", "latex": rf"\omml{{{digest}}}"}])
    with pytest.raises(LmdError, match="bad"):
        load_project(tmp_path)


@pytest.mark.parametrize("cell", [
    {"type": "formula", "latex": r"\frac{1}"},
    {"type": "formula", "latex": "x", "source": "cells/missing.tex"},
    {"type": "formula", "source": "../outside.tex"},
    {"type": "formula", "source": "cells/missing.tex"},
    {"type": "formula", "latex": r"\unknown{x}"},
    {"type": "formula"},
    {"type": "text", "content": r"До $\sqrt{x$"},
    {"type": "text", "content": r"$$\frac{1}$$"},
    {"type": "table", "rows": [[r"$x^^2$"]]},
])
def test_validate_rejects_invalid_equations_before_writing(tmp_path, cell):
    folder = project(tmp_path, [{"id": "bad", **cell}])
    target = tmp_path / "result.docx"
    target.write_bytes(b"preserve")
    runner = CliRunner()
    for args in (["validate", str(folder)], ["build", str(folder), "-o", str(target)]):
        result = runner.invoke(app, args)
        assert result.exit_code == 1 and "Ошибка" in result.output
    assert target.read_bytes() == b"preserve"


def test_no_math_in_code_and_currency_with_opt_out(tmp_path):
    cells = [{"id": "text", "type": "text", "content": r"`$x$` и \$5, $5 и $10. $x$"},
             {"id": "table", "type": "table", "rows": [["$x$"]]},
             {"id": "eq", "type": "formula", "content": "z^2"}]
    doc = render(load_project(project(tmp_path, cells)))
    assert expressions(doc) == ["x", "x", "z^{2}"]
    assert doc.paragraphs[0].text == "$x$ и $5, $5 и $10. "
    raw = render(load_project(project(tmp_path, cells, math=False)))
    assert expressions(raw) == ["z^{2}"]
    assert raw.tables[0].cell(0, 0).text == "$x$"


def test_legacy_export_with_literal_dollars_has_explicit_opt_in(tmp_path):
    (tmp_path / "cells").mkdir()
    (tmp_path / "cells/001_text.md").write_text("$x$", encoding="utf-8")
    (tmp_path / "layout.yaml").write_text("schema_version: 1\nextends: gost", encoding="utf-8")
    config = dict(meta={}, default_page_layout="default", layout="./layout.yaml")
    cells = [{"id": "text_001", "type": "text", "source": "cells/001_text.md"}]
    assert expressions(render(load_project(project(tmp_path, cells, **config)))) == []
    assert expressions(render(load_project(project(tmp_path, cells, **config, math=True)))) == ["x"]


def test_hyperlink_label_keeps_formula_position_in_both_modes(tmp_path):
    folder = project(tmp_path, [{"id": "t", "type": "text", "content": "[A $x$ B](https://example.org)"}])
    path = build(folder, tmp_path / "link.docx")
    for exact in (False, True):
        doc = render(load_project(import_docx(path, tmp_path / str(exact), preserve_word=exact)))
        link, = doc.element.xpath(".//w:hyperlink")
        assert [node.tag for node in link] == [qn("w:r"), qn("m:oMath"), qn("w:r")]


@pytest.mark.parametrize("exact", [False, True])
def test_foreign_displays_in_body_with_labels_and_multiple_equations_in_table(tmp_path, exact):
    def display(*letters):
        wrapper = OxmlElement("m:oMathPara")
        for letter in letters:
            wrapper.append(native(f"<m:r><m:t>{letter}</m:t></m:r>"))
        return wrapper

    doc = Document()
    doc.element.body.insert(0, display("a"))
    doc.element.body.insert(1, native("<m:r><m:t>b</m:t></m:r>"))
    p = doc.add_paragraph("Пример ")
    p._p.append(display("c"))
    p.add_run("\t(1)")
    p = doc.add_table(1, 1).cell(0, 0).paragraphs[0]
    p._p.append(display("d", "e"))
    p.add_run("\n")
    p._p.append(display("f"))
    src = tmp_path / "linked.docx"
    doc.save(src)
    folder = import_docx(src, tmp_path / "extracted", preserve_word=exact)
    result = render(load_project(folder))
    assert expressions(result) == list("abcdef")
    assert result.element.xpath(".//w:t/text()") == ["Пример ", "(1)"]
    if exact:
        assert result.part.blob == Document(src).part.blob


def test_exact_table_manual_line_break_between_inline_equations(tmp_path):
    folder = project(tmp_path, [{"id": "t", "type": "table", "rows": [["A $x$\nB $y$"]]}])
    path = build(folder, tmp_path / "src.docx")
    other = import_docx(path, tmp_path / "exact", preserve_word=True)
    assert render(load_project(other)).part.blob == Document(path).part.blob
    table, = other.glob("cells/*.yaml")
    table.write_text(table.read_text("utf-8").replace("B $y$", "Вторая строка $z$"), encoding="utf-8")
    result = render(load_project(other))
    assert expressions(result) == ["x", "z"]
    assert result.tables[0].cell(0, 0).text == "A \nВторая строка "
