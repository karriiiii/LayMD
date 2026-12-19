"""Structural checks for native, editable Word equations."""

from io import BytesIO
from zipfile import ZipFile

import pytest
from docx import Document
from docx.oxml.ns import nsmap, qn
from lxml import etree

from lmd.errors import LmdError
from lmd.math_latex import to_omml


def _xpath(node, path):
    return node.xpath(path, namespaces=nsmap)


def _text(node):
    return "".join(_xpath(node, ".//m:t/text()"))


def test_native_fraction_indexed_radical_and_scripts_survive_docx():
    math = to_omml(r"\frac{-b\pm\sqrt[3]{b^2-4ac}}{2a_i^j}")
    assert math.tag == qn("m:oMath")
    doc = Document()
    doc.add_paragraph()._p.append(math)
    stream = BytesIO()
    doc.save(stream)
    with ZipFile(stream) as package:
        xml = etree.fromstring(package.read("word/document.xml"))
    frac, = _xpath(xml, "./w:body/w:p/m:oMath/m:f")
    assert not _xpath(xml, ".//m:oMathPara")
    assert _text(frac[0]).startswith("−b±")
    assert _xpath(frac, "m:num/m:rad/m:deg/m:r/m:t/text()") == ["3"]
    assert _xpath(frac, "m:num/m:rad/m:e/m:sSup/m:sup/m:r/m:t/text()") == ["2"]
    pair, = _xpath(frac, "m:den/m:sSubSup")
    assert [_text(slot) for slot in pair] == ["a", "i", "j"]
    assert _xpath(to_omml(r"\sqrt{x}"), "m:rad/m:radPr/m:degHide/@m:val") == ["1"]


def test_limits_functions_and_differentials():
    math = to_omml(r"\sum_{n=1}^{\infty} \frac{1}{n^2}+\int_0^1 \sin(x)\,\mathrm{d}x")
    total, integral = _xpath(math, "m:nary")
    assert _xpath(total, "m:naryPr/m:chr/@m:val") == ["∑"]
    assert _xpath(total, "m:naryPr/m:limLoc/@m:val") == ["undOvr"]
    assert _text(total[1]) == "n=1" and _text(total[2]) == "∞"
    assert _xpath(total, "m:e/m:f/m:den/m:sSup")
    assert _xpath(integral, "m:naryPr/m:limLoc/@m:val") == ["subSup"]
    assert _xpath(integral, "m:e/m:func/m:fName/m:r/m:t/text()") == ["sin"]
    assert _xpath(integral, "m:e/m:func/m:e/m:d/m:e/m:r/m:t/text()") == ["x"]
    assert _xpath(math, "m:r/m:rPr/m:sty/@m:val") == ["p"]
    math = to_omml(r"\lim_{x\to0}{\frac{\sin{x}}{x}}")
    assert _xpath(math, "m:func/m:fName/m:limLow/m:lim//m:t/text()") == ["x", "→", "0"]


def test_limits_override_and_empty_operand():
    math = to_omml(r"\int\limits_0^1{x^2}+\prod\nolimits_{j=1}{}")
    assert _xpath(math, "m:nary/m:naryPr/m:limLoc/@m:val") == ["undOvr", "subSup"]
    assert _xpath(math, "m:nary[2]/m:naryPr/m:supHide/@m:val") == ["1"]
    assert not _xpath(math, "m:nary[2]/m:e/*")


def test_delimiters_binomial_and_accents():
    math = to_omml(r"\left\langle \vec{v} \middle| \hat{u} \right\rangle + \binom{n}{k}")
    first, second = _xpath(math, "m:d")
    assert _xpath(first, "m:dPr/*/@m:val") == ["⟨", "|", "⟩"]
    assert _xpath(first, "m:e/m:acc/m:accPr/m:chr/@m:val") == ["\u20d7", "\u0302"]
    assert _xpath(second, "m:e/m:f/m:fPr/m:type/@m:val") == ["noBar"]
    assert _text(second) == "nk"


def test_text_escaping_greek_and_fonts():
    math = to_omml(r"\alpha\leq\pi\neq\Gamma\times\beta\text{ при \{a\&b\} \\x }")
    assert _text(math) == "α≤π≠Γ×β при {a&b} \\x "
    assert _xpath(math, "m:r[m:rPr/m:nor]/m:t/@xml:space") == ["preserve"]
    style = to_omml(r"\mathbf{\mathit{x}}\in\mathbb{R}")
    assert _xpath(style, ".//m:sty/@m:val") == ["bi"]
    assert _xpath(style, ".//m:scr/@m:val") == ["double-struck"]


@pytest.mark.parametrize("env, delimiters", [
    ("pmatrix", ["(", ")"]), ("bmatrix", ["[", "]"]), ("cases", ["{", ""]), ("matrix", []),
])
def test_matrix_and_cases(env, delimiters):
    expr = r"\begin{ENV}a&\frac{b}{c}\\d_i&e\end{ENV}".replace("ENV", env)
    result = to_omml(expr)
    assert _xpath(result, "m:d/m:dPr/*/@m:val") == delimiters
    assert _xpath(result, ".//m:mcPr/m:count/@m:val") == ["2"]
    assert _xpath(result, ".//m:mcPr/m:mcJc/@m:val") == ["left" if env == "cases" else "center"]
    rows = _xpath(result, ".//m:m/m:mr")
    assert [[_text(cell) for cell in row] for row in rows] == [["a", "bc"], ["di", "e"]]


def test_multiline_equations_use_paired_alignments():
    result = to_omml(r"\begin{aligned}f(x)&=1\\g(x)&=\sin((x+1)^2)\end{aligned}")
    assert _xpath(result, ".//m:mcPr/m:mcJc/@m:val") == ["right", "left"]
    assert _xpath(result, ".//m:func/m:e/m:d")
    assert len(_xpath(result, ".//m:mr")) == 2


def test_annotations_and_operator_name():
    expr = to_omml(r"\boxed{\overset{a}{x}}+\underset{b}{y}+\operatorname{rank}(A)")
    assert _xpath(expr, "m:borderBox/m:e/m:limUpp/m:lim/m:r/m:t/text()") == ["a"]
    assert _xpath(expr, "m:limLow/m:lim/m:r/m:t/text()") == ["b"]
    assert _xpath(expr, "m:func/m:fName/m:r/m:t/text()") == ["rank"]


@pytest.mark.parametrize("formula", [
    "", "   ", "$x$", "a}", "{x", "{}", "x^", "x_1_2", "_j", "x^2^3", "a&b", "a\x00b",
    r"\unknown{a}", r"\frac{x}", r"\frac{}{x}", r"\sqrt[3{x}", r"\sqrt[]{y}",
    r"\left(x", r"\right)", r"\left a x \right b", r"\text{broken", r"\text{\unknown}",
    r"\begin{matrix}1&2\\3\end{matrix}", r"\begin{matrix}1\end{cases}",
    r"\begin{matrix}\end{matrix}", r"\begin{unknown}x\end{unknown}",
    "{" * 100 + "x" + "}" * 100, r"\sqrt" * 80 + "x", "x" * 17000,
])
def test_invalid_math_is_a_project_error(formula):
    with pytest.raises(LmdError, match="LaTeX"):
        to_omml(formula)


def test_parenthesized_bases_and_sum_operands_keep_scripts():
    s = to_omml(r"s=\sqrt{\frac{1}{n-1}\sum_{i=1}^{n}(x_i-\bar{x})^2}")
    nary, = _xpath(s, ".//m:nary")
    assert _xpath(nary, "m:e/m:sSup/m:sup//m:t/text()") == ["2"]
    assert _xpath(nary, "m:e/m:sSup/m:e/m:d/m:dPr/*/@m:val") == ["(", ")"]

    tco = to_omml(r"\frac{C_t}{(1+r)^t}")
    sup, = _xpath(tco, ".//m:den/m:sSup")
    assert _xpath(sup, "m:e/m:d/m:dPr/*/@m:val") == ["(", ")"]
    assert _text(sup.find(qn("m:e"))) == "1+r"
    assert _text(sup.find(qn("m:sup"))) == "t"

    nested = to_omml(r"((x+1)^2+y)^3")
    outer, = _xpath(nested, "m:sSup")
    assert _text(outer.find(qn("m:sup"))) == "3"
    assert _xpath(outer, "m:e/m:d/m:e/m:sSup/m:sup//m:t/text()") == ["2"]

    interval = to_omml(r"[0,1)")
    assert _text(interval) == "[0,1)"
    assert not _xpath(interval, ".//m:d")
