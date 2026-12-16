"""Create paired Word bookmark ranges around paragraph contents."""

from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph


def add_bookmarks(paragraph: Paragraph, names: list[str], start_id: int) -> None:
    """Enclose runs and links, leaving paragraph properties outside the ranges."""
    element = paragraph._p
    first = 1 if element.pPr is not None else 0
    for offset, name in enumerate(names):
        number = str(start_id + offset)
        start = OxmlElement("w:bookmarkStart")
        start.set(qn("w:id"), number)
        start.set(qn("w:name"), name)
        element.insert(first + offset, start)
        end = OxmlElement("w:bookmarkEnd")
        end.set(qn("w:id"), number)
        # Close nested ranges in reverse order.
        element.insert(len(element) - offset, end)
