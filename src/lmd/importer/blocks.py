"""Translate the Word body in its original order, including section boundaries."""

import re
from collections.abc import Iterator
from copy import deepcopy
from dataclasses import dataclass, field

from docx.document import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph

from ..errors import LmdError
from ..models.layout import Captions
from .images import ImageFiles, drawing_info
from .numbering import Numbering
from .paragraphs import escape_text, list_info, paragraph_bookmarks, paragraph_events
from .styles import Styles
from .tables import read_table


@dataclass
class Text:
    markdown: str
    role: str | None = None
    numbering: tuple[bool, int, int, str] | None = None
    caption: str | None = None
    bookmarks: list[str] = field(default_factory=list)
    heading: bool = False


# Other blocks contain manifest fields, including TableData until it is written to disk.
Block = Text | dict


def body_sections(document: Document, warnings: list[str]) -> Iterator[list[Paragraph | Table]]:
    """Descend through content controls and inserted text without duplicating table content."""
    body = document.element.body
    if body.xpath(".//w:ins | .//w:del | .//w:moveFrom | .//w:moveTo"):
        warnings.append("Для правок Word сохранена версия текста с принятыми изменениями.")
    if body.xpath(".//w:commentReference"):
        warnings.append("Примечания Word пропущены.")
    if body.xpath(".//w:altChunk"):
        warnings.append("Встроенные документы пропущены.")

    def walk(parent):
        for element in parent:
            if element.tag == qn("w:p"):
                yield Paragraph(element, document)
            elif element.tag == qn("w:tbl"):
                yield Table(element, document)
            elif element.tag in (qn("m:oMath"), qn("m:oMathPara")):
                # Some producers place display equations directly under w:body.
                wrapper = OxmlElement("w:p")
                if element.tag == qn("m:oMath"):
                    display = OxmlElement("m:oMathPara")
                    display.append(deepcopy(element))
                else:
                    display = deepcopy(element)
                wrapper.append(display)
                yield Paragraph(wrapper, document)
            elif element.tag in (qn("w:sdtContent"), qn("w:sdt"), qn("w:ins"), qn("w:moveTo"), qn("w:customXml")):
                yield from walk(element)
            elif element.tag not in (qn("w:sectPr"), qn("w:sdtPr"), qn("w:sdtEndPr"),
                                      qn("w:bookmarkStart"), qn("w:bookmarkEnd"), qn("w:del"), qn("w:moveFrom")):
                warnings.append(f"Пропущен элемент Word {element.tag.split('}')[-1]}.")

    blocks = []
    for block in walk(body):
        boundary = isinstance(block, Paragraph) and block._p.xpath("./w:pPr/w:sectPr")
        if not boundary or block._p.xpath(
            ".//w:t | .//m:oMath | .//w:br | .//w:drawing | .//w:tab | .//w:bookmarkStart"
        ):
            blocks.append(block)
        if boundary:
            yield blocks
            blocks = []
    if blocks or body.find(qn("w:sectPr")) is not None or not len(document.sections):
        yield blocks


def _text(paragraph: Paragraph, value: str, styles: Styles) -> Text:
    numbering = list_info(paragraph)
    role, override = styles.paragraph(paragraph, is_list=numbering is not None)
    caption = None
    heading = bool(re.fullmatch(r"h[1-6]", role))
    if role == "code" and not paragraph._p.xpath(
        ".//m:oMath | .//w:drawing | .//w:br[@w:type='page' or @w:type='column']"
    ):
        literal = paragraph.text
        size = max((len(m) for m in re.findall("~+", literal)), default=0)
        fence = "~" * max(3, size + 1)
        value = f"{fence}\n{literal}\n{fence}"
    elif role == "quote":
        value = "> " + value.replace("\n", "\n> ")
    elif heading:
        value = "#" * int(role[1]) + " " + value.replace("  \n", "&#10;")
    elif role == "caption" and not paragraph._p.xpath(".//m:oMath"):
        caption = paragraph.text
    return Text(value, override, numbering, caption, heading=heading)


def read_blocks(
    items, styles: Styles, images: ImageFiles, warnings: list[str], bookmarks: set[str],
) -> Iterator[Block]:
    for item in items:
        if isinstance(item, Table):
            try:
                data, repeat = read_table(item, warnings, styles, root=images.root)
            except LmdError:
                raise
            except (ValueError, IndexError) as exc:
                warnings.append(f"Таблица преобразована в текст. Причина — {exc}")
                for row in item._tbl.tr_lst:
                    if row.xpath(".//m:oMath"):
                        for node in row.xpath(".//w:p"):
                            for kind, value in paragraph_events(Paragraph(node, item), warnings, root=images.root):
                                if kind == "text":
                                    yield Text(value)
                                elif kind == "formula":
                                    yield {"type": "formula", "latex": value}
                        continue
                    value = "\t".join("".join(tc.xpath(".//w:t/text()")) for tc in row.tc_lst)
                    if value:
                        yield Text(escape_text(value))
            else:
                yield {"type": "table", "data": data, "repeat_header": repeat}
            continue

        events = paragraph_events(item, warnings, bookmarks, root=images.root)
        names = paragraph_bookmarks(item)
        if not events:
            # An empty Word paragraph has height, even though blank Markdown has none.
            role, override = styles.paragraph(item)
            yield {"type": "text", "content": "", "role": override or (role if role != "body" else None),
                   "bookmarks": names or None}
            continue
        if names and not any(kind in ("text", "formula") for kind, _ in events):
            yield {"type": "text", "content": "", "bookmarks": names}
        drawings = drawing_info(item, warnings)
        if drawings and len(events) > 1:
            warnings.append("Изображения внутри абзацев перенесены в отдельные блоки.")
        for kind, value in events:
            if kind == "text":
                text = _text(item, value, styles)
                text.bookmarks, names = names, []
                yield text
            elif kind == "formula":
                _, role = styles.paragraph(item)
                if names or list_info(item):
                    yield Text("$$" + value + "$$", role, list_info(item), bookmarks=names)
                    names = []
                else:
                    align = str(item._p.xpath("string(.//m:oMathParaPr/m:jc/@m:val)"))
                    yield {"type": "formula", "latex": value, "role": role,
                           "align": align if align in ("left", "right", "center") else "center"}
            elif kind == "textbox":
                yield {"type": "text", "markdown": value}
            elif kind == "image":
                source = images.extract(item, value)
                if source:
                    info = drawings[value].popleft() if drawings[value] else {}
                    align = item.alignment
                    name = align.name.lower() if align is not None else styles.resolve(item.style).get("align")
                    yield {"type": "image", "source": source, **info,
                           "align": name if name in ("center", "right") else "left"}
            elif kind == "page_break":
                yield {"type": "page_break"}
            elif kind == "column_break":
                yield {"type": "page_break", "kind": "column"}


def attach_captions(blocks: list[Block], counters: dict[str, int]) -> Iterator[Block]:
    """Only fold a caption into its object when regeneration gives identical text."""
    used = set()
    templates = Captions()
    for i, block in enumerate(blocks):
        if not isinstance(block, dict) or block["type"] not in ("image", "table"):
            continue
        kind = "figure" if block["type"] == "image" else "table"
        rule = getattr(templates, kind)
        j = i + (1 if rule.position == "below" else -1)
        if not 0 <= j < len(blocks) or j in used:
            continue
        neighbor = blocks[j]
        if not isinstance(neighbor, Text) or not neighbor.caption or neighbor.bookmarks:
            continue
        prefix = rule.template.format(index=counters[kind] + 1, title="")
        if neighbor.caption.startswith(prefix) and len(neighbor.caption) > len(prefix):
            block["caption"] = neighbor.caption[len(prefix):]
            counters[kind] += 1
            used.add(j)
    yield from (block for i, block in enumerate(blocks) if i not in used)


def group_text(blocks: Iterator[Block], numbering: Numbering) -> Iterator[dict]:
    """Store prose by section, keeping paragraph overrides out of the Markdown."""
    lines: list[str] = []
    roles: list[str | None] = []
    stack: list[tuple[str, int]] = []
    counters = numbering.counters

    def flush() -> dict:
        cell = {"type": "text", "markdown": "\n".join(lines)}
        if len(set(roles)) == 1:
            cell["role"] = roles[0]
        else:
            cell["block_roles"] = roles.copy()
        lines.clear()
        roles.clear()
        stack.clear()
        return cell

    for block in blocks:
        if not isinstance(block, Text):
            if lines:
                yield flush()
            yield block
            continue
        named = block.heading or bool(block.bookmarks)
        ref = numbering.reference(block.numbering, named) if block.numbering else None
        if ref or block.bookmarks:
            # Keep the target paragraph addressable even if preceding prose is edited.
            if lines:
                yield flush()
            yield {"type": "text", "markdown": block.markdown, "role": block.role,
                   "bookmarks": block.bookmarks or None, "numbering": ref}
            continue
        if not block.numbering:
            if stack:
                yield flush()
            if lines:
                lines.append("")
            lines.append(block.markdown)
            roles.append(block.role)
            continue

        ordered, level, start, key = block.numbering
        if lines and (not stack or (level == 0 and stack[0][0] != key) or roles[0] != block.role):
            yield flush()
        if not lines:
            roles.append(block.role)
        level = min(level, len(stack))
        del stack[level:]
        counter = counters.get((key, level), start)
        counters[key, level] = counter + 1
        for deeper in range(level + 1, 9):
            counters.pop((key, deeper), None)
        marker = f"{counter}. " if ordered else "- "
        indent = " " * sum(size for _, size in stack)
        stack.append((key, len(marker)))
        continuation = "\n" + indent + " " * len(marker)
        lines.append(indent + marker + block.markdown.replace("\n", continuation))
    if lines:
        yield flush()
