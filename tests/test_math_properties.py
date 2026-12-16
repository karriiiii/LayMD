"""Native appearance follows only matching, editable LMD equations."""

import json

import pytest
from docx import Document
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, nsmap, qn

import lmd
from lmd.equations import equation_source
from lmd.math_latex import to_omml
from lmd.math_properties import apply_math, capture_math, validate_math


def _word(value, color="224466"):
    return parse_xml(f"""<m:oMath {nsdecls('m', 'w')}><m:r>
        <w:rPr><w:color w:val="{color}"/></w:rPr><m:t>{value}</m:t>
    </m:r></m:oMath>""")


def _paragraph(*nodes):
    p = Document().add_paragraph()
    p._p.extend(nodes)
    return p


def _properties():
    source = _paragraph(_word("x"), _word("x", "113355"))
    rendered = _paragraph(to_omml("x"), to_omml("x"))
    return json.loads(json.dumps(capture_math(source, rendered)))


def test_capture_skips_equivalent_xml_and_nonmatching_expressions():
    original = _paragraph(parse_xml(f"""<math:oMath xmlns:math="{nsmap['m']}">
        <math:r><math:t>x</math:t></math:r>
    </math:oMath>"""), _word("y"))
    generated = _paragraph(to_omml("x"), to_omml("z"))
    assert capture_math(original, generated) == {}
    assert capture_math(original, _paragraph(to_omml("x"))) == {}
    validate_math({})
    before = generated._p.xml
    apply_math(generated, {})
    assert generated._p.xml == before


def test_edit_first_duplicate_in_markdown_before_rebuilding_portable_archive(tmp_path):
    doc = Document()
    p = doc.add_paragraph("Первая ")
    p._p.append(_word("x"))
    p.add_run(", вторая ")
    p._p.append(_word("x", "113355"))
    source = tmp_path / "input.docx"
    doc.save(source)
    project = lmd.import_docx(source, tmp_path / "exact.lmd", preserve_word=True)
    portable = lmd.make_portable(project, tmp_path / "portable")
    markdown, = portable.glob("cells/*.md")
    text = markdown.read_text(encoding="utf-8")
    assert text.count("$x$") == 2
    markdown.write_text(text.replace("$x$", r"$\frac{a}{b}$", 1), encoding="utf-8")
    edited = lmd.pack(portable, tmp_path / "edited.lmd")
    rebuilt = Document(lmd.build(edited, tmp_path / "result.docx"))
    paragraph, = rebuilt.paragraphs
    assert paragraph.text == "Первая , вторая "
    first, second = paragraph._p.xpath("./m:oMath")
    assert equation_source(first) == r"\frac{a}{b}"
    assert first.find(".//w:color", nsmap) is None
    assert equation_source(second) == "x"
    assert second.find(".//w:color", nsmap).get(qn("w:val")) == "113355"


def test_word_groups_styled_symbols_and_omits_explicit_display_alignment():
    native = parse_xml(f"""<m:oMath {nsdecls('m')}><m:r>
        <m:rPr><m:sty m:val="b"/></m:rPr><m:t>abc</m:t>
    </m:r></m:oMath>""")
    original = OxmlElement("m:oMathPara")
    original.append(native)
    generated = parse_xml(f"""<m:oMathPara {nsdecls('m')}>
        <m:oMathParaPr><m:jc m:val="center"/></m:oMathParaPr></m:oMathPara>""")
    generated.append(to_omml(equation_source(native)))
    target = _paragraph(generated)
    assert target._p.xpath(".//m:t/text()") == ["a", "b", "c"]
    props = capture_math(_paragraph(original), target)
    validate_math(props)
    apply_math(target, props)
    assert not target._p.xpath("./m:oMathPara/m:oMathParaPr")
    assert target._p.xpath("./m:oMathPara/m:oMath/m:r/m:t/text()") == ["abc"]


def test_changed_native_expression_cannot_replace_another_source():
    props = _properties()
    props["changes"][0]["xml"] = props["changes"][0]["xml"].replace(">x<", ">z<")
    p = _paragraph(to_omml("x"), to_omml("x"))
    apply_math(p, props)
    assert p._p.xpath(".//m:t/text()") == ["x", "x"]
    assert p._p.xpath(".//w:color/@w:val") == ["113355"]


@pytest.mark.parametrize("xml", [
    "<broken", "<!DOCTYPE math>" + f'<m:oMath {nsdecls("m")}/>',
    f'<m:oMath {nsdecls("m", "r")}><m:r r:id="rId1"><m:t>x</m:t></m:r></m:oMath>',
    f'<m:oMath {nsdecls("m", "w")}><w:fldSimple w:instr="PAGE"/></m:oMath>',
    f'<m:oMath {nsdecls("m")}><m:oMath/></m:oMath>',
    f'<m:oMath {nsdecls("m")}><m:phant><m:e><m:r><m:t>x</m:t></m:r></m:e></m:phant></m:oMath>',
    f'<m:oMath {nsdecls("m")}><m:r><m:t>x</m:t></m:r></m:oMath><!--extra-->',
])
def test_invalid_xml_rejected_before_first_replacement(xml):
    properties = _properties()
    properties["changes"][1]["xml"] = xml
    p = _paragraph(to_omml("x"), to_omml("x"))
    before = p._p.xml
    with pytest.raises(lmd.LmdError):
        validate_math(properties)
    with pytest.raises(lmd.LmdError):
        apply_math(p, properties)
    assert p._p.xml == before


@pytest.mark.parametrize("invalid", [0, 2, False, "1", -1])
def test_duplicate_or_invalid_occurrence_rejected(invalid):
    properties = _properties()
    properties["changes"][1]["index"] = invalid
    with pytest.raises(lmd.LmdError):
        validate_math(properties)
