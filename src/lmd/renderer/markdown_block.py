"""Convert markdown-it tokens to Word blocks without flattening nested markup."""

from dataclasses import dataclass
from urllib.parse import unquote

from docx.shared import Cm, Pt
from docx.text.paragraph import Paragraph
from markdown_it.tree import SyntaxTreeNode

from ..models.manifest import TextCell
from .bookmarks import add_bookmarks
from .context import ALIGNMENTS, RenderContext
from .formula_block import add_equation, display_role
from .oxml_utils import make_hyperlink, new_list, number_paragraph
from .table_block import create_table_grid

_BREAKS = {"softbreak": " ", "hardbreak": "\n"}
_LISTS = {"bullet_list", "ordered_list"}


@dataclass
class _MarkdownRenderer:
    ctx: RenderContext
    cell: TextCell
    role: str | None = None
    first_paragraph: Paragraph | None = None

    def inline(
        self,
        node: SyntaxTreeNode,
        paragraph: Paragraph,
        marks: frozenset[str] = frozenset(),
    ) -> None:
        for child in node.children:
            if child.type == "math_inline":
                add_equation(self.ctx, paragraph, child.content)
                continue
            if child.type == "link":
                href = str(child.attrGet("href") or "")
                start = len(paragraph._p)
                self.inline(child, paragraph, marks)
                elements = list(paragraph._p)[start:]
                if href.startswith("#"):
                    name = unquote(href[1:])
                    if name in self.ctx.bookmarks:
                        make_hyperlink(paragraph, elements, "#" + name)
                elif href.lower().startswith(("https://", "http://", "mailto:")):
                    make_hyperlink(paragraph, elements, href)
                continue
            if child.children:
                self.inline(child, paragraph, marks | {child.type})
                continue

            if child.is_nested:
                continue
            text = _BREAKS.get(child.type, child.content)
            if not text:
                continue
            run = paragraph.add_run(text)
            # Leaving absent attributes unset preserves the inherited paragraph font.
            if "strong" in marks:
                run.bold = True
            if "em" in marks:
                run.italic = True
            if "s" in marks:
                run.font.strike = True
            if "u" in marks:
                run.underline = True
            if "sup" in marks:
                run.font.superscript = True
            elif "sub" in marks:
                run.font.subscript = True
            if child.type == "code_inline":
                code = self.ctx.project.layout.block_rules["code"]
                run.font.name = code.font
                run.font.size = Pt(code.size_pt)

    def table(self, node: SyntaxTreeNode) -> None:
        rows = [row for group in node.children for row in group.children]
        cols = len(rows[0].children)
        grid = create_table_grid(self.ctx, len(rows), cols)
        for row, targets in zip(rows, grid, strict=True):
            for source, cell in zip(row.children, targets, strict=True):
                paragraph = cell.paragraphs[0]
                role = "table_header" if source.type == "th" else "table_cell"
                self.ctx.style(paragraph, self.role or role)
                align = str(source.attrGet("style") or "").removeprefix("text-align:")
                if align:
                    paragraph.alignment = ALIGNMENTS[align]
                self.inline(source, paragraph)

    def paragraph(self, role: str, depth: int, num_id: int | None) -> Paragraph:
        paragraph = self.ctx.document.add_paragraph()
        if self.first_paragraph is None:
            self.first_paragraph = paragraph
        self.ctx.style(paragraph, self.role or role)
        if depth:
            level = min(depth - 1, 8)  # Word allows nine list levels.
            fmt = paragraph.paragraph_format
            fmt.left_indent = Cm(0.75 * (level + 1))
            fmt.first_line_indent = Cm(-0.75 if num_id is not None else 0)
            if num_id is not None:
                number_paragraph(paragraph, num_id, level)
        return paragraph

    def blocks(
        self,
        parent: SyntaxTreeNode,
        body: str = "body",
        depth: int = 0,
        num_id: int | None = None,
    ) -> None:
        # A list item can start with a child list or table, or have no content.
        first = parent.children[0].type if parent.children else None
        if num_id is not None and (first in _LISTS or first in (None, "table")):
            self.paragraph(body, depth, num_id)

        for index, block in enumerate(parent.children):
            if parent.type == "root":
                roles = self.cell.block_roles
                block_role = roles[index] if index < len(roles) else None
                self.role = block_role or self.cell.role
            if block.type in _LISTS:
                ordered = block.type == "ordered_list"
                start = int(block.attrs.get("start", 1))
                list_id = new_list(self.ctx.document, ordered, start)
                for item in block.children:
                    self.blocks(item, body, depth + 1, list_id)
            elif block.type == "blockquote":
                self.blocks(block, "quote", depth, num_id)
            elif block.type == "table":
                self.table(block)
            elif block.type == "math_block":
                role = self.role or display_role(self.ctx)
                paragraph = self.paragraph(role, depth, num_id)
                add_equation(self.ctx, paragraph, block.content, display=True, role=role)
            elif block.type in ("fence", "code_block"):
                paragraph = self.paragraph("code", depth, num_id)
                paragraph.add_run(block.content.removesuffix("\n"))
            else:
                role = body
                if block.type == "heading":
                    role = block.tag if block.tag in self.ctx.project.layout.block_rules else "h3"
                self.inline(block, self.paragraph(role, depth, num_id))
            # Continuation paragraphs keep the indentation without a second marker.
            num_id = None


def render_text(ctx: RenderContext, cell: TextCell) -> None:
    tree = ctx.project.markdown[cell.id]
    renderer = _MarkdownRenderer(ctx, cell, cell.role)
    if cell.content == "":
        renderer.paragraph("body", 0, None)
    else:
        renderer.blocks(tree)
    first = renderer.first_paragraph
    if first is not None:
        if ref := cell.numbering:
            number_paragraph(first, ctx.list_id(ref.id), ref.level - 1)
        if cell.bookmarks:
            add_bookmarks(first, cell.bookmarks, ctx.next_bookmark)
            ctx.next_bookmark += len(cell.bookmarks)
