"""Exercise Word-native structures as well as compatibility with the LaTeX reader."""

from html import escape

import pytest
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from lxml import etree

from lmd.errors import LmdError
from lmd.math_latex import to_omml
from lmd.math_omml import to_latex


def equation(body):
    return parse_xml(f'<m:oMath {nsdecls("m", "w")}>{body}</m:oMath>')


def run(text):
    return f"<m:r><m:t>{escape(text)}</m:t></m:r>"


def arg(text, tag="e"):
    return f"<m:{tag}>{run(text)}</m:{tag}>"


def test_word_fraction_script_root_and_detached_property_nodes():
    element = equation(f"""
        <m:f>
          <m:fPr><m:type m:val="bar"/><m:ctrlPr><w:rPr><w:i/></w:rPr></m:ctrlPr></m:fPr>
          <m:num><m:argPr><m:argSz m:val="1"/></m:argPr>
            <m:rad>{arg('3', 'deg')}
              <m:e><m:sSubSup>{arg('xy')}{arg('i', 'sub')}{arg('2', 'sup')}</m:sSubSup></m:e>
            </m:rad>
          </m:num>
          <m:den><m:rad><m:radPr><m:degHide m:val="true"/></m:radPr><m:deg/>
            {arg('αx−β')}
          </m:rad></m:den>
        </m:f>""")
    original = etree.tostring(element)
    assert to_latex(element) == r"\frac{\sqrt[3]{{xy}_{i}^{2}}}{\sqrt{\alpha x-\beta}}"
    assert etree.tostring(element) == original


def test_word_display_equation_and_adjacent_commands_across_runs():
    display = parse_xml(f"""<m:oMathPara {nsdecls('m', 'w')}>
        <m:oMathParaPr><m:jc m:val="centerGroup"/></m:oMathParaPr>
        <m:oMath><m:r><w:rPr><w:sz w:val="24"/></w:rPr><m:t>π</m:t></m:r>
        {run('r≤')}{run('x+γy')}</m:oMath></m:oMathPara>""")
    assert to_latex(display) == r"\pi r\le x+\gamma y"


@pytest.mark.parametrize("operator,limits,body,expected", [
    ('<m:chr m:val="∑"/>', arg('i=0', 'sub') + arg('∞', 'sup'), arg('i'),
     r"\sum_{i=0}^{\infty}{i}"),
    ('<m:chr m:val="∏"/><m:supHide m:val="on"/>', arg('n', 'sup'), arg('x'),
     r"\prod{x}"),
    ('<m:chr m:val="∫"/><m:limLoc m:val="undOvr"/>', arg('0', 'sub') + arg('1', 'sup'),
     arg('xdx'), r"\int\limits_{0}^{1}{xdx}"),
    ('<m:chr m:val="∑"/><m:limLoc m:val="subSup"/>', arg('k', 'sub'), '<m:e/>',
     r"\sum\nolimits_{k}{}"),
    ('<m:subHide/><m:supHide/>', '<m:sub/><m:sup/>', arg('f(x)dx'), r"\int{f(x)dx}"),
])
def test_nary_properties_and_optional_limits(operator, limits, body, expected):
    xml = f'<m:nary><m:naryPr>{operator}</m:naryPr>{limits}{body}</m:nary>'
    assert to_latex(equation(xml)) == expected
    assert to_latex(to_omml(expected)) == expected


def test_split_word_function_runs_and_nested_limit():
    expression = equation(f"""
        <m:func><m:fName>{run('si')}{run('n')}</m:fName>{arg('x')}</m:func>
        {run('+')}
        <m:func><m:fName><m:limLow>{arg('lim')}{arg('x→0', 'lim')}</m:limLow></m:fName>
        {arg('y')}</m:func>
        {run('+')}
        <m:func>{arg('rank', 'fName')}{arg('A')}</m:func>""")
    assert to_latex(expression) == r"\sin{x}+\lim_{x\to0}{y}+\operatorname{rank}{A}"


def test_word_brackets_with_several_slots_and_non_ascii_labels():
    equation_xml = equation(f"""<m:d>
        <m:dPr><m:begChr m:val="⟨"/><m:endChr m:val="⟩"/><m:sepChr m:val="|"/></m:dPr>
        {arg('x')}{arg('y')}</m:d>{run('z')}""")
    expected = r"\left\langle x\middle|y\right\rangle z"
    assert to_latex(equation_xml) == expected
    assert to_latex(to_omml(expected)) == expected


def test_word_array_of_equations_and_cases():
    rows = f"<m:eqArr>{arg('a=b')}{arg('c=d')}</m:eqArr>"
    assert to_latex(equation(rows)) == r"\begin{aligned}a=b \\ c=d\end{aligned}"
    props = '<m:dPr><m:begChr m:val="{"/><m:endChr m:val=""/></m:dPr>'
    assert to_latex(equation(f"<m:d>{props}<m:e>{rows}</m:e></m:d>")) == (
        r"\begin{cases}a=b \\ c=d\end{cases}"
    )


def test_word_normal_text_preserves_spaces_symbols_and_escaped_backslash():
    text = r" пример 100%_A #{B} $x & \temp "
    element = equation(
        f"<m:r><m:rPr><m:nor/></m:rPr><m:t>{escape(text)}</m:t></m:r>"
    )
    latex = to_latex(element)
    assert latex == r"\text{ пример 100\%\_A \#\{B\} \$x \& \\temp }"
    assert "".join(to_omml(latex).itertext()) == text


@pytest.mark.parametrize("source", [
    r"x_{k}^{2}+\sqrt{2}-y^{n}", r"\frac{\alpha x}{y_{i}}", r"\binom{n}{k}",
    r"\sin^{2}{x}+\cos^{2}{x}", r"\log_{2}{N}", r"\lim_{n\to\infty}{x_{n}}",
    r"\alpha x\,y\quad z", r"\mathbf{\mathit{z}}", r"\operatorname{rank}{A}",
    r"\int_{a}^{b}{\frac{1}{x}\,dx}", r"\sum_{k=0}^{N}{a_{k}}",
    r"\left(\frac{1}{x}\right)", r"\left\{x\middle|y\right\}",
    r"\vec{x}+\hat{y}+\bar{a}+\dot{p}+\ddot{q}",
    r"\overline{x}+\underline{y}+\overbrace{a+b}+\underbrace{z}",
    r"\overset{a}{x}+\underset{b}{x}+\boxed{c}",
    r"\mathbb{R}+\mathcal{F}+\mathfrak{g}+\mathbf{v}+\mathrm{d}",
    r"\begin{matrix}a & b \\ c & d\end{matrix}",
    r"\begin{pmatrix}-1 \\ 0 \\ 1\end{pmatrix}",
    r"\begin{bmatrix}a & b \\ c & d\end{bmatrix}",
    r"\begin{aligned}a & =b \\ c & =d\end{aligned}",
    r"\begin{cases}x & x>0 \\ 0 & x\le0\end{cases}",
])
def test_roundtrip_supported_latex(source):
    assert to_latex(to_omml(source)) == source


@pytest.mark.parametrize("body", [
    "", run(""), run("  "), "<m:phant/>", "<m:unknown/>", run("a") + "lost",
    f"<m:f>{arg('n', 'num')}</m:f>", f"<m:rad>{arg('a')}<m:unexpected/></m:rad>",
    f"<m:f>{arg('a', 'num')}<m:den/></m:f>",
    f"<m:sSup>{arg('x')}{arg('i', 'sup')}{arg('j', 'sup')}</m:sSup>",
    f"<m:acc><m:accPr><m:chr m:val='?'/></m:accPr>{arg('x')}</m:acc>",
    f"<m:m><m:mr>{arg('x')}</m:mr><m:mr>{arg('y')}{arg('z')}</m:mr></m:m>",
    f"<m:nary><m:naryPr><m:chr m:val='?'/></m:naryPr>{arg('a')}</m:nary>",
    f"<m:borderBox><m:borderBoxPr><m:strikeH/></m:borderBoxPr>{arg('a')}</m:borderBox>",
    f"{run('a')}<w:bookmarkStart/>", "<m:r><m:t>v</m:t><w:drawing/></m:r>",
])
def test_unsupported_or_malformed_equations_request_fallback(body):
    with pytest.raises(LmdError):
        to_latex(equation(body))


def test_rejects_multiple_equations_in_single_display():
    para = etree.Element(qn("m:oMathPara"))
    para.extend([equation(run("a")), equation(run("b"))])
    with pytest.raises(LmdError):
        to_latex(para)
