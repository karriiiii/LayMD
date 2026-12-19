"""Render validated structured tables using the active section's text width."""

from itertools import accumulate, pairwise

from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_ROW_HEIGHT_RULE, WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Emu, Pt, Twips
from docx.table import _Cell

from ..models.manifest import TableCell
from ..models.table import TableData
from .context import ALIGNMENTS, RenderContext
from .formula_block import add_equation
from .oxml_utils import (
    hide_cell_borders,
    repeat_header,
    set_table_borders,
    set_table_indent,
    shade_cell,
)

_HEIGHT_RULES = {
    "auto": WD_ROW_HEIGHT_RULE.AUTO,
    "at_least": WD_ROW_HEIGHT_RULE.AT_LEAST,
    "exact": WD_ROW_HEIGHT_RULE.EXACTLY,
}


def create_table_grid(
    ctx: RenderContext,
    rows: int,
    cols: int,
    header_count: int = 1,
    repeat: bool = True,
    data: TableData | None = None,
) -> list[tuple[_Cell, ...]]:
    """Prepare an unmerged Word grid shared by Markdown and structured tables."""
    table = ctx.document.add_table(rows=rows, cols=cols)
    table.alignment = WD_TABLE_ALIGNMENT[data.align.upper()] if data else WD_TABLE_ALIGNMENT.CENTER
    if data:
        if data.indent_cm:
            set_table_indent(table, Cm(data.indent_cm).twips)
        set_table_borders(table, data.border_width_pt, data.border_color_hex)
    else:
        set_table_borders(table)
    table.autofit = False

    # Round boundaries to Word's native units so the column widths add up exactly.
    percentages = data.col_widths_percent if data and data.col_widths_percent else [100 / cols] * cols
    width = ctx.width
    if data and (data.width_cm or data.width_percent):
        preferred = table._tbl.tblPr.find(qn("w:tblW"))
        if preferred is None:
            preferred = OxmlElement("w:tblW")
            table._tbl.tblPr.insert_element_before(
                preferred, "w:jc", "w:tblInd", "w:tblBorders", "w:shd", "w:tblLayout", "w:tblCellMar", "w:tblLook"
            )
        if data.width_cm:
            width = min(ctx.width, Cm(data.width_cm))
            kind, value = "dxa", Emu(width).twips
        else:
            width = round(ctx.width * data.width_percent / 100)
            kind, value = "pct", round(data.width_percent * 50)
        preferred.set(qn("w:type"), kind)
        preferred.set(qn("w:w"), str(value))
    total = Emu(width).twips
    edges = (round(total * p / 100) for p in accumulate(percentages, initial=0))
    widths = [Twips(end - start) for start, end in pairwise(edges)]
    for column, width in zip(table.columns, widths, strict=True):
        column.width = width

    # Set tcW before merging. python-docx sums the widths of the merged cells.
    grid = []
    for i, row in enumerate(table.rows):
        if data and data.row_heights_pt and data.row_heights_pt[i] is not None:
            row.height = Pt(data.row_heights_pt[i])
        if data and data.row_height_rules and data.row_height_rules[i] is not None:
            row.height_rule = _HEIGHT_RULES[data.row_height_rules[i]]
        if i < header_count and repeat:
            repeat_header(row)
        grid.append(row.cells)
        for target, width in zip(grid[i], widths, strict=True):
            target.width = width
            if i < header_count and not data:
                shade_cell(target, "E3EAF2")
            target.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    return grid


def render_table(ctx: RenderContext, cell: TableCell) -> None:
    data = ctx.project.tables[cell.id]
    header_count = len(data.headers)
    ctx.caption("table", cell.caption, "above")
    grid = create_table_grid(
        ctx,
        rows=header_count + len(data.rows),
        cols=data.column_count,
        header_count=header_count,
        repeat=cell.repeat_header,
        data=data,
    )

    for i, j, entry in data.placements():
        fill = entry.background_hex or ("E3EAF2" if i < header_count else None)
        for offset, row in enumerate(grid[i : i + entry.rowspan]):
            if fill and fill != "auto":
                shade_cell(row[j], fill.lstrip("#").upper())
            if entry.hidden_borders:
                # Vertical continuations have their own left, right and bottom edges.
                edges = [edge for edge in entry.hidden_borders
                         if (edge != "top" or offset == 0)
                         and (edge != "bottom" or offset == entry.rowspan - 1)]
                if edges:
                    hide_cell_borders(row[j], edges)
        target = grid[i][j]
        if entry.rowspan > 1 or entry.colspan > 1:
            target = target.merge(grid[i + entry.rowspan - 1][j + entry.colspan - 1])
        target.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT[entry.vertical_align.upper()]
        paragraph = target.paragraphs[0]
        fallback = "table_header" if i < header_count else "table_cell"
        role = cell.role or entry.role or fallback
        ctx.style(paragraph, role)
        align = entry.align or (data.col_aligns[j] if data.col_aligns else None)
        text = "" if entry.text is None else str(entry.text)
        for kind, value in ctx.project.table_parts.get(text, [("text", text)]):
            if kind != "text":
                add_equation(ctx, paragraph, value, display=kind == "math_block", role=role, align=align)
                continue
            run = paragraph.add_run(value)
            if entry.bold is not None:
                run.bold = entry.bold
            if entry.italic is not None:
                run.italic = entry.italic
            if entry.underline is not None:
                run.underline = entry.underline
        if (cell.caption and ctx.project.layout.captions.table.position == "below"
                and i + entry.rowspan == len(grid)):
            paragraph.paragraph_format.keep_with_next = True
        if align:
            paragraph.alignment = ALIGNMENTS[align]
    ctx.caption("table", cell.caption, "below")
