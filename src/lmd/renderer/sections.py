"""Apply a page layout to a fresh Word section."""

from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.section import Section
from docx.shared import Mm, Pt
from docx.styles.style import ParagraphStyle
from docx.text.paragraph import Paragraph

from ..models.layout import PageColumns, PageLayout, PageNumber
from .context import ALIGNMENTS
from .oxml_utils import add_page_field, apply_style, set_page_start


def _numbering(section: Section, number: PageNumber) -> None:
    # Word copies the previous sectPr, so remove its format even when start_at is None.
    set_page_start(section, number.start_at)
    if number.format == "decimal":
        return
    properties = section._sectPr
    numbering = properties.find(qn("w:pgNumType"))
    if numbering is None:
        numbering = OxmlElement("w:pgNumType")
        properties.insert_element_before(numbering, "w:cols", "w:docGrid", "w:sectPrChange")
    numbering.set(qn("w:fmt"), number.format)


def _write_line(
    paragraph: Paragraph, text: str, align: str, number: PageNumber | None
) -> None:
    paragraph.alignment = ALIGNMENTS[number.align if number else align]
    fmt = paragraph.paragraph_format
    fmt.first_line_indent = 0
    fmt.line_spacing = 1.0
    fmt.space_before = fmt.space_after = Pt(0)
    if number is None:
        paragraph.add_run(text)
        return
    offset = number.text_offset
    if offset is None:
        if text and not text[-1].isspace():
            text += " "
        offset = len(text)
    if text[:offset]:
        paragraph.add_run(text[:offset])
    add_page_field(paragraph)
    if text[offset:]:
        paragraph.add_run(text[offset:])


def _write_columns(section: Section, columns: PageColumns) -> None:
    props = section._sectPr
    # Clear attributes and children inherited when Word clones a section.
    cols = props.find(qn("w:cols"))
    if cols is None:
        cols = OxmlElement("w:cols")
        props.insert_element_before(cols, "w:formProt", "w:vAlign", "w:titlePg", "w:docGrid")
    else:
        cols.clear()
    cols.set(qn("w:space"), str(Mm(columns.gap_mm).twips))
    if columns.count != 1:
        cols.set(qn("w:num"), str(columns.count))
    if columns.separator:
        cols.set(qn("w:sep"), "1")
    if columns.items:
        cols.set(qn("w:equalWidth"), "0")
        for item in columns.items:
            col = OxmlElement("w:col")
            col.set(qn("w:w"), str(Mm(item.width_mm).twips))
            if item.gap_mm is not None:
                col.set(qn("w:space"), str(Mm(item.gap_mm).twips))
            cols.append(col)


def configure_section(
    section: Section, page: PageLayout, body_style: ParagraphStyle | None = None
) -> None:
    section.start_type = WD_SECTION[page.start_type.upper()]
    section.orientation = (
        WD_ORIENT.LANDSCAPE if page.orientation == "landscape" else WD_ORIENT.PORTRAIT
    )
    section.page_width, section.page_height = map(Mm, page.dimensions_mm)
    margins = page.margins_mm
    section.left_margin = Mm(margins.left)
    section.right_margin = Mm(margins.right)
    section.top_margin = Mm(margins.top)
    section.bottom_margin = Mm(margins.bottom)
    section.gutter = Mm(page.gutter_mm)
    section.header_distance = Mm(page.header_distance_mm)
    section.footer_distance = Mm(page.footer_distance_mm)
    _write_columns(section, page.columns)
    section.header.is_linked_to_previous = False
    section.footer.is_linked_to_previous = False
    number = page.page_number
    _numbering(section, number)
    for part, position, text, align in (
        (section.header, "top", page.header_text, page.header_align),
        (section.footer, "bottom", page.footer_text, page.footer_align),
    ):
        field = number if number.show and number.position == position else None
        if not text and field is None:
            continue
        paragraph = part.paragraphs[0]
        if body_style is not None:
            apply_style(paragraph, body_style)
        elif "LMD body" in section.part.styles:
            paragraph.style = "LMD body"
        _write_line(paragraph, text, align, field)
