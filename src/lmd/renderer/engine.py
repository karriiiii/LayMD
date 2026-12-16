"""Render a validated snapshot and save it atomically."""

from collections.abc import Callable
from datetime import date, datetime, time
from pathlib import Path
from typing import TYPE_CHECKING

from docx import Document
from docx.document import Document as WordDocument
from docx.enum.text import WD_BREAK

from ..errors import LmdError
from ..loader.resolver import Project, load_project
from ..models.manifest import PageBreakCell
from ..output import atomic_output
from .context import RenderContext
from .formula_block import render_formula
from .image_block import render_image
from .markdown_block import render_text
from .oxml_utils import clear_template_dates
from .sections import configure_section
from .table_block import render_table

if TYPE_CHECKING:
    from ..formatting import RenderTrace


def _page_break(ctx: RenderContext, cell: PageBreakCell) -> None:
    if cell.kind == "column":
        paragraph = ctx.document.add_paragraph()
        paragraph.add_run().add_break(WD_BREAK.COLUMN)
        ctx.column += 1
    else:
        paragraph = ctx.document.add_page_break()
        ctx.column = 0
    if cell.role:
        ctx.style(paragraph, cell.role)


RENDERERS: dict[str, Callable] = {
    "text": render_text,
    "formula": render_formula,
    "image": render_image,
    "table": render_table,
    "page_break": _page_break,
}


def render(project: Project) -> WordDocument:
    """Create an editable python-docx document without writing it to disk."""
    if project.manifest.word_layout:
        if project.word_layout is None:
            raise LmdError("Для word_layout нужен импорт с --preserve-word")
        document = project.word_layout.render(project)
    else:
        document = _render_portable(project)
    _metadata(document, project)
    return document


def _metadata(document: WordDocument, project: Project) -> None:
    manifest = project.manifest
    props = document.core_properties
    clear_template_dates(props)
    props.title = manifest.meta.title
    props.author = manifest.meta.author
    props.comments = manifest.meta.description
    props.subject = manifest.meta.subject
    props.keywords = manifest.meta.keywords
    props.language = manifest.meta.language
    if isinstance(manifest.meta.date, date):
        props.created = props.modified = datetime.combine(manifest.meta.date, time.min)
    elif manifest.meta.date:
        try:
            props.created = props.modified = datetime.fromisoformat(manifest.meta.date)
        except ValueError:
            props.comments = manifest.meta.description or manifest.meta.date


def _render_portable(project: Project, trace: "RenderTrace | None" = None) -> WordDocument:
    document = Document()
    manifest = project.manifest
    # A first-cell override configures the initial section without an empty lead page.
    cells = manifest.cells
    active = (cells[0].page_layout if cells else None) or manifest.default_page_layout
    pages = project.layout.page_layouts
    ctx = RenderContext(document, project, pages[active])
    ctx.install_styles()
    configure_section(document.sections[0], ctx.page, ctx.styles["body"])
    if project.formatting:
        from ..formatting import RenderTrace

        trace = RenderTrace()
    if trace is not None:
        trace.start(active, ctx.styles)
    body = document.element.body
    for index, cell in enumerate(cells):
        changed = cell.page_layout is not None and cell.page_layout != active
        if changed:
            active = cell.page_layout
            ctx.page = pages[active]
            ctx.column = 0
            configure_section(document.add_section(), ctx.page, ctx.styles["body"])
            if trace is not None:
                trace.section(active, body.sectPr.getprevious())
        if cell.type == "page_break" and cell.kind == "page":
            # A next-page section break already performs the requested page break.
            following = cells[index + 1].page_layout if index + 1 < len(cells) else None
            page_starts = {"new_page", "even_page", "odd_page"}
            if changed and ctx.page.start_type in page_starts:
                continue
            if following and following != active and pages[following].start_type in page_starts:
                continue
        if trace is not None:
            previous = body.sectPr.getprevious()
        RENDERERS[cell.type](ctx, cell)
        if trace is not None:
            first = body[0] if previous is None else previous.getnext()
            trace.record(cell.id, first, body.sectPr)
    if project.formatting and trace is not None:
        project.formatting.apply(document, project, trace)
    return document


def build(project: Path | str | Project, output: Path | str) -> Path:
    """Validate inputs, render and replace the output only on successful completion."""
    loaded = project if isinstance(project, Project) else load_project(project)
    output = Path(output)
    if output.suffix.lower() != ".docx":
        raise LmdError("Выходной документ должен иметь расширение .docx")
    document = render(loaded)
    try:
        with atomic_output(output) as temporary:
            document.save(temporary)
    except OSError as exc:
        raise LmdError(f"Не удалось сохранить {output}: {exc}") from exc
    return output
