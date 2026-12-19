"""Small WordprocessingML operations missing from python-docx's public API."""

from docx.document import Document
from docx.opc.coreprops import CoreProperties
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.section import Section
from docx.shape import InlineShape
from docx.styles.style import ParagraphStyle
from docx.table import Table, _Cell, _Row
from docx.text.paragraph import Paragraph
from lxml.etree import _Element

from ..models.layout import NumberingLevel


def _word(tag: str, **attributes: str | int) -> _Element:
    element = OxmlElement(f"w:{tag}")
    for key, value in attributes.items():
        element.set(qn(f"w:{key}"), str(value))
    return element


def clear_template_dates(properties: CoreProperties) -> None:
    """Discard creation and modification dates of python-docx's bundled template."""
    properties._element.remove_all("dcterms:created", "dcterms:modified")


def set_alt_text(shape: InlineShape, text: str) -> None:
    shape._inline.docPr.set("descr", text)


def make_hyperlink(paragraph: Paragraph, elements: list[_Element], url: str) -> None:
    """Keep styled runs and inline equations in their original order."""
    if not elements:
        return
    link = _word("hyperlink")
    if url.startswith("#"):
        link.set(qn("w:anchor"), url[1:])
    else:
        link.set(qn("r:id"), paragraph.part.relate_to(url, RT.HYPERLINK, is_external=True))
    elements[0].addprevious(link)
    link.extend(elements)


def apply_style(paragraph: Paragraph, style: ParagraphStyle) -> None:
    # These are installed LMD styles. Avoid looking up the default Word style for every paragraph.
    paragraph._p.style = style.style_id


def set_table_indent(table: Table, twips: int) -> None:
    table._tbl.tblPr.insert_element_before(
        _word("tblInd", type="dxa", w=twips), "w:tblBorders", "w:shd", "w:tblLayout", "w:tblLook"
    )


def set_table_borders(table: Table, width_pt: float = 0.5, color: str = "000000") -> None:
    borders = _word("tblBorders")
    color = color if color == "auto" else color.lstrip("#").upper()
    size = max(2, round(width_pt * 8))  # Word line widths use eighths of a point.
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        if width_pt:
            borders.append(_word(edge, val="single", sz=size, space=0, color=color))
        else:
            borders.append(_word(edge, val="nil"))
    table._tbl.tblPr.insert_element_before(
        borders, "w:shd", "w:tblLayout", "w:tblCellMar", "w:tblLook"
    )


def hide_cell_borders(cell: _Cell, hidden: list[str]) -> None:
    borders = _word("tcBorders")
    for edge in ("top", "left", "bottom", "right"):
        if edge in hidden:
            borders.append(_word(edge, val="nil"))
    cell._tc.get_or_add_tcPr().insert_element_before(borders, "w:shd", "w:vAlign")


def shade_cell(cell: _Cell, color: str) -> None:
    props = cell._tc.get_or_add_tcPr()
    props.insert_element_before(_word("shd", val="clear", fill=color), "w:vAlign")


def repeat_header(row: _Row) -> None:
    row._tr.get_or_add_trPr().append(_word("tblHeader", val=1))


def set_page_start(section: Section, start_at: int | None) -> None:
    # add_section() clones the preceding sectPr, including its restart setting.
    props = section._sectPr
    props.remove_all("w:pgNumType")
    if start_at is not None:
        props.insert_element_before(
            _word("pgNumType", start=start_at), "w:cols", "w:docGrid", "w:sectPrChange"
        )


def add_page_field(paragraph: Paragraph) -> None:
    paragraph.add_run()._r.append(_word("fldChar", fldCharType="begin"))
    instruction = _word("instrText")
    instruction.set(qn("xml:space"), "preserve")
    instruction.text = " PAGE "
    paragraph.add_run()._r.append(instruction)
    paragraph.add_run()._r.append(_word("fldChar", fldCharType="end"))


def set_outline_level(style: ParagraphStyle, level: int) -> None:
    style.element.get_or_add_pPr().append(_word("outlineLvl", val=level))


def set_character_spacing(style: ParagraphStyle, points: float) -> None:
    style.element.get_or_add_rPr().insert_element_before(
        _word("spacing", val=round(points * 20)), "w:sz", "w:szCs", "w:u"
    )


def _numbering_element(document: Document) -> _Element:
    part = document.part
    try:
        return part.part_related_by(RT.NUMBERING).element
    except KeyError:
        from docx.opc.constants import CONTENT_TYPE as CT
        from docx.opc.packuri import PackURI
        from docx.parts.numbering import NumberingPart

        numbering_el = OxmlElement("w:numbering")
        numbering_part = NumberingPart(
            PackURI("/word/numbering.xml"), CT.WML_NUMBERING, numbering_el, part.package,
        )
        part.relate_to(numbering_part, RT.NUMBERING)
        return numbering_part.element


def new_list(
    document: Document, ordered: bool = True, start: int = 1,
    *, levels: list[NumberingLevel] | None = None,
) -> int:
    numbering = _numbering_element(document)
    ids = numbering.xpath("./w:abstractNum/@w:abstractNumId")
    abstract_id = max(map(int, ids), default=-1) + 1
    abstract = _word("abstractNum", abstractNumId=abstract_id)
    abstract.append(_word("multiLevelType", val="multilevel"))
    if levels is None:
        levels = [NumberingLevel(
            start=start, format="decimal" if ordered else "bullet",
            template=f"%{i + 1}." if ordered else "•",
        ) for i in range(9)]
    for index, spec in enumerate(levels):
        level = _word("lvl", ilvl=index)
        level.append(_word("start", val=spec.start))
        level.append(_word("numFmt", val=spec.format))
        level.append(_word("suff", val=spec.suffix))
        level.append(_word("lvlText", val=spec.template))
        level.append(_word("lvlJc", val="left"))
        abstract.append(level)
    numbering.insert_element_before(abstract, "w:num", "w:numIdMacAtCleanup")
    return numbering.add_num(abstract_id).numId


def number_paragraph(paragraph: Paragraph, num_id: int, level: int) -> None:
    props = paragraph._p.get_or_add_pPr().get_or_add_numPr()
    props.get_or_add_ilvl().val = level
    props.get_or_add_numId().val = num_id
