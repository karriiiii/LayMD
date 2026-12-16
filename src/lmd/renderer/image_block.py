from io import BytesIO

from docx.shared import Cm, Emu, Mm

from ..models.manifest import ImageCell
from .context import ALIGNMENTS, RenderContext
from .oxml_utils import set_alt_text


def render_image(ctx: RenderContext, cell: ImageCell) -> None:
    ctx.caption("figure", cell.caption, "above")
    paragraph = ctx.document.add_paragraph()
    ctx.style(paragraph, cell.role or "body")
    if cell.align or not cell.role:
        paragraph.alignment = ALIGNMENTS[cell.align or "center"]
    fmt = paragraph.paragraph_format
    fmt.first_line_indent = 0
    fmt.line_spacing = 1.0
    if cell.caption and ctx.project.layout.captions.figure.position == "below":
        fmt.keep_with_next = True
    if cell.width_cm is not None:
        width = min(Cm(cell.width_cm), ctx.width)
    else:
        width = Emu(round(ctx.width * (cell.width_percent or 100) / 100))
    shape = paragraph.add_run().add_picture(BytesIO(ctx.project.images[cell.id]), width=width)
    if cell.alt_text:
        set_alt_text(shape, cell.alt_text)
    max_height = Mm(ctx.page.usable_height_mm)
    if shape.height > max_height:
        shape.width = Emu(round(shape.width * max_height / shape.height))
        shape.height = max_height
    ctx.caption("figure", cell.caption, "below")
