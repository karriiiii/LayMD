"""Read section geometry, default headers/footers and live PAGE fields."""

from copy import deepcopy
from dataclasses import dataclass
from typing import get_args

from docx.enum.section import WD_ORIENT
from docx.oxml.ns import qn
from docx.section import Section
from docx.shared import Length, Mm, Twips
from docx.text.paragraph import Paragraph
from lxml.etree import _Element, iterwalk

from ..models.layout import (
    PAPER_MM, Margins, NumberFormat, PageColumn, PageColumns, PageLayout, PageNumber,
)

_MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"


def _mm(length: Length | None, default: float) -> float:
    """Shortest convenient millimetre value that retains the source twip."""
    if length is None:
        return default
    for places in (0, 1, 2):
        value = round(length.mm, places)
        if Mm(value).twips == length.twips:
            return value
    return length.mm


def _sheet(section: Section, warnings: list[str]) -> dict:
    landscape = section.orientation == WD_ORIENT.LANDSCAPE
    width = section.page_width
    height = section.page_height
    if not width or not height:
        warnings.append("Размер листа не задан, выбран A4.")
        return {"size": "A4", "orientation": "landscape" if landscape else "portrait"}
    if width > height and not section._sectPr.xpath("w:pgSz/@w:orient"):
        landscape = True
    orientation = "landscape" if landscape else "portrait"
    for name, (w, h) in PAPER_MM.items():
        if landscape:
            w, h = h, w
        # Word producers differ by one twip for a few ISO sheet dimensions.
        if abs(width.twips - Mm(w).twips) <= 1 and abs(height.twips - Mm(h).twips) <= 1:
            return {"size": name, "orientation": orientation}
    return {
        "size": "custom", "orientation": orientation,
        "width_mm": _mm(width, 0), "height_mm": _mm(height, 0),
    }


def _story(section: Section, kind: str, warnings: list[str]) -> _Element | None:
    # Asking python-docx for .paragraphs on a linked header can *create* a part.
    # Read the most recent explicit reference instead, following its local r:id.
    ref = f"w:{kind}Reference[@w:type='default']"
    links = section._sectPr.xpath(f"./{ref}/@r:id")
    if not links:
        links = section._sectPr.xpath(f"preceding::w:sectPr[{ref}][1]/{ref}/@r:id")
    if not links:
        return None
    part = section.part.related_parts.get(links[-1])
    if part is None or not hasattr(part, "element"):
        warnings.append(f"Не удалось прочитать колонтитул {kind}.")
        return None
    root = part.element
    if root.find(f".//{_MC}AlternateContent") is None:
        return root
    # Floating Word fields often have both DrawingML and a legacy VML copy.
    # Work on a copy because several sections can reference this same part.
    root = deepcopy(root)
    for alternate in root.iter(_MC + "AlternateContent"):
        selected = alternate.find(_MC + "Choice")
        if selected is None:
            selected = alternate.find(_MC + "Fallback")
        for branch in list(alternate):
            if branch is not selected:
                alternate.remove(branch)
    return root


def _anchor_alignment(anchor: _Element, section: Section, default: str) -> str:
    """Approximate a floating field by aligning it within the section's text area."""
    position = anchor.find(qn("wp:positionH"))
    if position is None:
        return default
    align = position.findtext(qn("wp:align"))
    if align in {"left", "center", "right"}:
        return align
    origin = position.get("relativeFrom")
    offset = position.findtext(qn("wp:posOffset"))
    extent = anchor.find(qn("wp:extent"))
    if origin not in {"page", "margin"} or not offset or extent is None:
        return default
    left = (section.left_margin or 0) + (section.gutter or 0)
    right = (section.page_width or 0) - (section.right_margin or 0)
    if right <= left:
        return default
    try:
        # Word specifies both the offset and frame width in EMU.
        center = int(offset) + int(extent.get("cx", "")) / 2
    except (ValueError, OverflowError):
        return default
    if origin == "margin":
        center += left
    stops = {"left": left, "center": (left + right) / 2, "right": right}
    return min(stops, key=lambda key: abs(stops[key] - center))


_FIELD_FORMATS = {
    "roman": "lowerRoman", "ROMAN": "upperRoman",
    "alphabetic": "lowerLetter", "ALPHABETIC": "upperLetter", "Arabic": "decimal",
}


def _alignment(paragraph: Paragraph) -> str:
    values = paragraph._p.xpath("w:pPr/w:jc/@w:val")
    style = paragraph.style
    seen = set()
    while not values and style is not None and style.style_id not in seen:
        seen.add(style.style_id)
        values = style.element.xpath("w:pPr/w:jc/@w:val")
        style = style.base_style
    value = values[0] if values else "left"
    return {"center": "center", "right": "right", "end": "right"}.get(value, "left")


@dataclass
class _Story:
    text: str = ""
    align: str = "left"
    offset: int | None = None
    format: str | None = None
    anchor: _Element | None = None

    def field(self, instruction: str, node: _Element, warnings: list[str]) -> bool:
        """Return True to discard a PAGE field's cached display value."""
        words = instruction.split()
        if not words or words[0].upper() != "PAGE":
            name = words[0] if words else "Word"
            warnings.append(f"В колонтитуле сохранено только значение поля {name}.")
            return False
        if self.offset is not None:
            warnings.append("В колонтитуле сохранено только первое поле PAGE.")
            return True
        self.offset = len(self.text)
        self.anchor = next(node.iterancestors(qn("wp:anchor")), None)
        for symbol, value in zip(words, words[1:]):
            if symbol == "\\*" and value in _FIELD_FORMATS:
                self.format = _FIELD_FORMATS[value]
            elif symbol == "\\*" and value.upper() not in {"MERGEFORMAT", "CHARFORMAT"}:
                warnings.append(f"Пропущен формат {value} поля PAGE.")
        return True


def _read_story(section: Section, kind: str, warnings: list[str]) -> _Story:
    story = _Story()
    root = _story(section, kind, warnings)
    if root is None:
        return story
    if root.xpath(".//m:oMath"):
        warnings.append("Формулы в колонтитулах сохраняются только при импорте с --preserve-word.")
    if root.xpath(".//w:tbl | .//w:drawing | .//w:pict | .//w:hyperlink | .//w:ptab"):
        warnings.append("В сложном колонтитуле сохраняются только текст и поле PAGE.")
    paragraphs = root.xpath(".//w:p[not(ancestor::w:p)]")
    if len(paragraphs) > 1:
        warnings.append("Абзацы колонтитула объединены переносами строк.")
    for index, paragraph in enumerate(paragraphs):
        if index:
            story.text += "\n"
        if story.offset is None:
            story.align = _alignment(Paragraph(paragraph, section))
        # A complex field may split its instruction and its result across runs.
        instruction = None
        skip_result = False
        for event, node in iterwalk(paragraph, events=("start", "end")):
            if event == "end":
                if node.tag == qn("w:fldSimple"):
                    skip_result = False
                continue
            if node.tag == qn("w:fldSimple"):
                skip_result = story.field(node.get(qn("w:instr"), ""), node, warnings)
            elif node.tag == qn("w:fldChar"):
                kind_of_char = node.get(qn("w:fldCharType"))
                if kind_of_char == "begin":
                    instruction = ""
                elif kind_of_char in ("separate", "end"):
                    if instruction is not None:
                        skip_result = story.field(instruction, node, warnings)
                        instruction = None
                    if kind_of_char == "end":
                        skip_result = False
            elif node.tag == qn("w:instrText") and instruction is not None:
                instruction += node.text or ""
            elif not skip_result and instruction is None:
                if node.tag == qn("w:t"):
                    story.text += node.text or ""
                elif node.tag in (qn("w:tab"), qn("w:ptab")) and node.getparent().tag == qn("w:r"):
                    story.text += "\t"
                elif node.tag in (qn("w:br"), qn("w:cr")):
                    story.text += "\n"
    if story.anchor is not None and not story.text.strip():
        story.align = _anchor_alignment(story.anchor, section, story.align)
    return story


def _columns(section: Section, warnings: list[str]) -> PageColumns:
    cols = section._sectPr.find(qn("w:cols"))
    if cols is None:
        return PageColumns()
    try:
        count = int(cols.get(qn("w:num"), "1"))
        items = []
        if cols.get(qn("w:equalWidth")) not in {"1", "true", "on"}:
            for col in cols.findall(qn("w:col")):
                gap = col.get(qn("w:space"))
                items.append(PageColumn(
                    width_mm=_mm(Twips(int(col.get(qn("w:w"), "0"))), 0),
                    gap_mm=_mm(Twips(int(gap)), 0) if gap is not None else None,
                ))
        return PageColumns(
            # In unequal mode Word infers the count from the child elements.
            count=len(items) or count,
            gap_mm=_mm(Twips(int(cols.get(qn("w:space"), "720"))), 12.7),
            separator=cols.get(qn("w:sep")) in {"1", "true", "on"},
            items=items,
        )
    except (ValueError, OverflowError):
        warnings.append("Некорректная разметка колонок заменена одной колонкой.")
        return PageColumns()


def read_page(section: Section, warnings: list[str]) -> PageLayout:
    """Import one Word section without modifying any source relationships."""
    props = section._sectPr
    if section.different_first_page_header_footer or props.xpath(
        "w:headerReference[@w:type='even'] | w:footerReference[@w:type='even']"
    ):
        warnings.append("Колонтитулы первой и чётных страниц заменены основными.")
    header = _read_story(section, "header", warnings)
    footer = _read_story(section, "footer", warnings)
    if header.offset is not None and footer.offset is not None:
        warnings.append("Из двух полей PAGE сохранено поле верхнего колонтитула.")
    selected = header if header.offset is not None else footer
    start = props.xpath("w:pgNumType/@w:start")
    formats = props.xpath("w:pgNumType/@w:fmt")
    fmt = selected.format or (formats[0] if formats else "decimal")
    if fmt not in get_args(NumberFormat):
        warnings.append(f"Формат номера страницы {fmt} заменён на decimal.")
        fmt = "decimal"
    start_at = None
    if start:
        try:
            start_at = int(start[0])
            if start_at < 0:
                raise ValueError
        except ValueError:
            warnings.append("Некорректное начало нумерации страниц пропущено.")
            start_at = None
    number = PageNumber(
        show=selected.offset is not None,
        align=selected.align if selected.offset is not None else "center",
        position="top" if selected is header else "bottom",
        text_offset=selected.offset if selected.text else None,
        format=fmt,
        start_at=start_at,
    )
    margins = {}
    for side, default in Margins().model_dump().items():
        value = _mm(getattr(section, f"{side}_margin"), default)
        if value < 0:
            warnings.append(f"Отрицательное поле {side} заменено положительным.")
        margins[side] = abs(value)
    return PageLayout(
        **_sheet(section, warnings),
        start_type=section.start_type.name.lower(),
        margins_mm=Margins(**margins),
        columns=_columns(section, warnings),
        gutter_mm=_mm(section.gutter, 0),
        header_distance_mm=_mm(section.header_distance, 12.7),
        footer_distance_mm=_mm(section.footer_distance, 12.7),
        header_text=header.text, header_align=header.align,
        footer_text=footer.text, footer_align=footer.align,
        page_number=number,
    )
