"""Styles, active geometry and counters shared by cell renderers."""

from dataclasses import dataclass, field
from typing import Literal

from docx.document import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.shared import Cm, Mm, Pt, RGBColor
from docx.styles.style import ParagraphStyle
from docx.text.paragraph import Paragraph

from ..loader.resolver import Project
from ..models.layout import PageLayout
from ..models.manifest import TextCell
from .oxml_utils import apply_style, new_list, set_character_spacing, set_outline_level

ALIGNMENTS = {
    "left": WD_ALIGN_PARAGRAPH.LEFT,
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
    "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
}


@dataclass
class RenderContext:
    document: Document
    project: Project
    page: PageLayout
    counters: dict[str, int] = field(default_factory=lambda: {"figure": 0, "table": 0})
    column: int = 0
    styles: dict[str, ParagraphStyle] = field(default_factory=dict)
    list_ids: dict[str, int] = field(default_factory=dict)
    bookmarks: set[str] = field(default_factory=set)
    next_bookmark: int = 0

    def __post_init__(self) -> None:
        for cell in self.project.manifest.cells:
            if isinstance(cell, TextCell):
                self.bookmarks.update(cell.bookmarks)
        # Avoid colliding with bookmark IDs already present in preserved Word XML.
        existing = self.document.element.body.xpath(".//w:bookmarkStart/@w:id")
        if existing:
            nums = []
            for raw in existing:
                try:
                    nums.append(int(raw))
                except ValueError:
                    pass
            if nums:
                self.next_bookmark = max(nums) + 1

    def list_id(self, name: str) -> int:
        if name not in self.list_ids:
            levels = self.project.layout.numbering[name]
            self.list_ids[name] = new_list(self.document, levels=levels)
        return self.list_ids[name]

    @property
    def width(self) -> int:
        """Usable horizontal space in EMU for both images and tables."""
        return Mm(self.page.width_for_column_mm(self.column))

    def install_styles(self) -> None:
        styles = self.document.styles
        normal = styles["Normal"]
        by_name = {
            s.name: s for s in styles
            if s.type == WD_STYLE_TYPE.PARAGRAPH and s.name
        }
        used_ids = {s.style_id for s in styles if s.style_id}
        next_idx = 0
        for role, rule in self.project.layout.block_rules.items():
            name = f"LMD {role}"
            if name in by_name:
                style = by_name[name]
                # Clear properties that add/append instead of replacing.
                ppr = style.element.pPr
                if ppr is not None:
                    for tag in ("w:tabs", "w:outlineLvl"):
                        ppr.remove_all(tag)
                rpr = style.element.rPr
                if rpr is not None:
                    rpr.remove_all("w:spacing")
            else:
                style = styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
                # Word style IDs generated from names can collide when a role contains spaces.
                while f"LmdStyle{next_idx}" in used_ids:
                    next_idx += 1
                style.style_id = f"LmdStyle{next_idx}"
                used_ids.add(style.style_id)
                next_idx += 1
                style.base_style = normal
            self.styles[role] = style
            font = style.font
            font.name = rule.font
            font.size = Pt(rule.size_pt)
            font.bold = rule.bold
            font.italic = rule.italic
            font.underline = rule.underline
            font.strike = rule.strike
            font.small_caps = rule.small_caps
            font.all_caps = rule.uppercase
            font.color.rgb = RGBColor.from_string(rule.color_hex.lstrip("#"))
            if rule.character_spacing_pt:
                set_character_spacing(style, rule.character_spacing_pt)
            fmt = style.paragraph_format
            fmt.alignment = ALIGNMENTS[rule.align]
            if rule.line_spacing_rule == "multiple":
                fmt.line_spacing = rule.line_spacing
            else:
                fmt.line_spacing = Pt(rule.line_spacing)
                if rule.line_spacing_rule == "at_least":
                    fmt.line_spacing_rule = WD_LINE_SPACING.AT_LEAST
            fmt.left_indent = Cm(rule.left_indent_cm)
            fmt.right_indent = Cm(rule.right_indent_cm)
            fmt.first_line_indent = Cm(rule.first_line_indent_cm)
            for tab in rule.tab_stops:
                fmt.tab_stops.add_tab_stop(
                    Cm(tab.position_cm), WD_TAB_ALIGNMENT[tab.align.upper()], WD_TAB_LEADER[tab.leader.upper()]
                )
            fmt.space_before = Pt(rule.space_before_pt)
            fmt.space_after = Pt(rule.space_after_pt)
            fmt.page_break_before = rule.page_break_before
            fmt.keep_with_next = rule.keep_with_next
            fmt.keep_together = rule.keep_together
            fmt.widow_control = rule.widow_control
            if rule.outline_level is not None:
                set_outline_level(style, rule.outline_level - 1)
            elif role in ("h1", "h2", "h3", "h4", "h5", "h6"):
                set_outline_level(style, int(role[1]) - 1)

    def style(self, paragraph: Paragraph, role: str) -> None:
        apply_style(paragraph, self.styles[role])

    def caption(
        self, kind: Literal["figure", "table"], title: str | None, position: str
    ) -> None:
        rule = getattr(self.project.layout.captions, kind)
        if not title or position != rule.position:
            return
        self.counters[kind] += 1
        text = rule.template.format(index=self.counters[kind], title=title)
        paragraph = self.document.add_paragraph(text)
        self.style(paragraph, "caption")
        if position == "above":
            paragraph.paragraph_format.keep_with_next = True
