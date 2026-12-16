"""Math is parsed by Markdown rules, while YAML cell text remains literal."""

import pytest

from lmd.errors import LmdError
from lmd.loader.markdown import parse_markdown, split_math


def math(text, **opts):
    nodes = [node for node in parse_markdown(text, **opts).walk() if node.type.startswith("math_")]
    assert all(node.attrs == {} and not node.children for node in nodes)
    return [(node.type, node.content) for node in nodes]


def test_inline_math_preserves_latex_and_neighboring_markdown():
    text = r"**Формула $ \frac{x_1}{a*b} $** и $x$$y$, $z \ne \$5$."
    assert math(text) == [
        ("math_inline", r"\frac{x_1}{a*b}"),
        ("math_inline", "x"), ("math_inline", "y"), ("math_inline", r"z \ne \$5"),
    ]
    elements = parse_markdown(text).children[0].children[0].children
    assert any(node.type == "strong" for node in elements)
    assert math(r"$x\\$ и $\alpha$") == [("math_inline", r"x\\"), ("math_inline", r"\alpha")]


def test_display_interrupts_paragraphs_even_without_empty_lines():
    document = "до\n$$  x_1 + y_2  $$\nпосле\n$$\n\\begin{matrix}\na & b \\\\ \nc & d\n\\end{matrix}\n$$\nитог"
    root = parse_markdown(document)
    assert [node.type for node in root.children] == [
        "paragraph", "math_block", "paragraph", "math_block", "paragraph",
    ]
    assert math(document) == [
        ("math_block", "x_1 + y_2"),
        ("math_block", "\\begin{matrix}\na & b \\\\ \nc & d\n\\end{matrix}"),
    ]


def test_math_inside_lists_quotes_and_tables():
    source = (
        "1. $a$\n   - $b$\n   - $$\n     c^2\n     $$\n2. $$d$$\n\n"
        "> $$\n> e\n> $$\n\n"
        "| $f$ | g |\n|---|---|\n| **$h$** | $i$ |\n$$j$$"
    )
    assert math(source) == [
        ("math_inline", "a"), ("math_inline", "b"), ("math_block", "c^2"),
        ("math_block", "d"), ("math_block", "e"), ("math_inline", "f"),
        ("math_inline", "h"), ("math_inline", "i"), ("math_block", "j"),
    ]


@pytest.mark.parametrize("text", [
    r"\$x\$", r"\$\$text\$\$", "Цена $5 и $10", "От $10.00 до $20.95",
    "10$ — 20$", "10 $ и 20 $", "от $ 5 до $ 10", "$", "Одинокий $x", "Пусто $  $",
    "Символы $$ и $$.", "текст $$x$$ внутри", "обычный $x\ny$ текст",
    "`$x$`", "`$$`", "~~~tex\n$$\nx\n$$\n~~~", "    $$x$$", "Цена $5 и `$x$`",
])
def test_literal_dollars_and_code(text):
    assert math(text) == []


def test_currency_does_not_consume_math_that_follows():
    assert math("Цена $5 и $x^2$.") == [("math_inline", "x^2")]
    assert math(r"Цена $5 и $\alpha$.") == [("math_inline", r"\alpha")]
    assert math("Цена $5 и $10. Далее $1+2$.") == [("math_inline", "1+2")]
    assert math("от $5 до $ 10") == []
    assert math("$5-$10") == []


def test_formula_can_touch_digits_on_either_side():
    source = r"2$x$ и $z$2, 5$\alpha$6, 2$x$$y$4."
    expected = [("math_inline", s) for s in ["x", "z", r"\alpha", "x", "y"]]
    assert math(source) == expected
    assert [part for part in split_math(source) if part[0] != "text"] == expected
    assert split_math("2$x$3") == [("text", "2"), ("math_inline", "x"), ("text", "3")]
    assert math("2$x^2$ и $2x$2") == [("math_inline", "x^2"), ("math_inline", "2x")]


@pytest.mark.parametrize("block", ["$$", "$$x", "$$\nx", "$$$$", "$$   $$", "$$\n\n$$"])
def test_malformed_display_blocks_report_starting_line(block):
    with pytest.raises(LmdError, match=r"\$\$.*2"):
        parse_markdown("Перед\n" + block)


def test_legacy_projects_keep_literal_dollars():
    assert math("$x$ и $y$\n$$\na\n$$\n$$", math=False) == []
    assert math("$x$") == [("math_inline", "x")]


def test_plain_cell_math_preserves_every_other_character():
    text = r"  **A** \folder\a \$5 & [link] $\frac{1}{2}$$y$ <u>x</u>  "
    assert split_math(text) == [
        ("text", r"  **A** \folder\a $5 & [link] "),
        ("math_inline", r"\frac{1}{2}"), ("math_inline", "y"),
        ("text", " <u>x</u>  "),
    ]
    assert split_math("") == []
    assert split_math(r"\$ и $5–$10") == [("text", "$ и $5–$10")]
    assert split_math("  $$ x+y $$ ") == [
        ("text", "  "), ("math_block", "x+y"), ("text", " "),
    ]
    assert split_math("a $$x$$ b") == [("text", "a $$x$$ b")]
    assert split_math("$x$\n$y$") == [
        ("math_inline", "x"), ("text", "\n"), ("math_inline", "y"),
    ]


@pytest.mark.parametrize("newline", ["\n", "\r\n", "\r"])
def test_cell_display_math_on_consecutive_lines(newline):
    assert split_math("$$x$$" + newline + "$$y$$") == [
        ("math_block", "x"), ("text", newline), ("math_block", "y"),
    ]
    source = newline.join(["до", "  $$ x $$  ", "", "итог $y$", r"$$\frac{1}{2}$$", ""])
    assert split_math(source) == [
        ("text", "до" + newline + "  "), ("math_block", "x"),
        ("text", "  " + newline * 2 + "итог "), ("math_inline", "y"),
        ("text", newline), ("math_block", r"\frac{1}{2}"), ("text", newline),
    ]


@pytest.mark.parametrize("line", ["$$", "$$x", "$$    $$"])
def test_cell_display_error_reports_actual_line(line):
    with pytest.raises(LmdError, match=r"\$\$.*3"):
        split_math("before\n$$ok$$\n" + line)


@pytest.mark.parametrize("text", ["$5/$10", "10$,20$", "$1.99, $2.50", "$5–$10", "10 $ или 20 $"])
def test_price_separators_are_literal(text):
    assert split_math(text) == [("text", text)]
    assert not math(text)


def test_prices_do_not_interfere_with_formula_operands():
    assert math("2$x-1$3 и 2$1 - x$3") == [("math_inline", "x-1"), ("math_inline", "1 - x")]
    assert split_math(r"\\$x$ и \\\$5") == [
        ("text", "\\\\"), ("math_inline", "x"), ("text", " и \\\\$5"),
    ]


def test_real_yaml_table_emits_consecutive_word_displays_with_a_line_break(tmp_path):
    from docx import Document
    from docx.oxml.ns import qn

    from lmd import build, load_project

    (tmp_path / "manifest.yaml").write_text(
        """schema_version: 1
layout: presets/gost_basic.yaml
cells:
  - type: table
    id: calculations
    data:
      rows:
        - - |-
            $$x$$
            $$y$$
          - 'Цена $5 и $10'
""", encoding="utf-8")
    project = load_project(tmp_path)
    assert project.equations.order == ["x", "y"]
    doc = Document(build(project, tmp_path / "output.docx"))
    first, second = doc.tables[0].rows[0].cells
    paragraph = first.paragraphs[0]._p
    assert [e.tag for e in paragraph if e.tag != qn("w:pPr")] == [
        qn("m:oMathPara"), qn("w:r"), qn("m:oMathPara"),
    ]
    assert len(paragraph.xpath("./w:r/w:br")) == 1
    assert paragraph.xpath(".//m:t/text()") == ["x", "y"]
    assert second.text == "Цена $5 и $10"
