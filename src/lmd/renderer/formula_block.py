"""Editable Office Math objects in paragraphs and standalone display blocks."""

from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

from ..models.manifest import FormulaCell
from .context import ALIGNMENTS, RenderContext


def display_role(ctx: RenderContext) -> str:
    return "formula" if "formula" in ctx.styles else "body"


def add_equation(ctx: RenderContext, paragraph: Paragraph, source: str, *,
                 display: bool = False, role: str = "body", align: str | None = None) -> None:
    equation = ctx.project.equations.copy(source)
    if not display:
        paragraph._p.append(equation)
        return
    if not align:
        align = ctx.project.layout.block_rules[role].align if role != "body" else "center"
    if align == "justify":
        align = "center"
    paragraph.alignment = ALIGNMENTS[align]
    if role == "body":
        paragraph.paragraph_format.first_line_indent = 0
    container = OxmlElement("m:oMathPara")
    props = OxmlElement("m:oMathParaPr")
    jc = OxmlElement("m:jc")
    jc.set(qn("m:val"), align)
    props.append(jc)
    container.extend([props, equation])
    paragraph._p.append(container)


def render_formula(ctx: RenderContext, cell: FormulaCell) -> None:
    paragraph = ctx.document.add_paragraph()
    role = cell.role or display_role(ctx)
    ctx.style(paragraph, role)
    add_equation(ctx, paragraph, ctx.project.texts[cell.id], display=True, role=role, align=cell.align)
