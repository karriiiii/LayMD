"""Translate a Word paragraph into inline Markdown and ordered non-text events."""

import re
from collections.abc import Iterator
from itertools import groupby
from pathlib import Path
from typing import NamedTuple
from urllib.parse import quote, urlsplit

from docx.document import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml.ns import nsmap, qn
from docx.text.paragraph import Paragraph
from docx.text.run import Run
from lxml.etree import _Element

from ..equations import equation_source, inline_display
from ..loader.markdown import parse_markdown

_ESCAPES = str.maketrans({c: "\\" + c for c in "\\`*_[]<>#~|&$"})
_MARKER = re.compile(r"^(?:(\d{1,9})([.)])(?=\s|$)|([+-])(?=\s|$)|(-)(?=-))")
_MONOSPACE = {"consolas", "courier", "courier new", "cascadia code", "cascadia mono", "monaco"}
_TEXT = {
    qn("w:tab"): "\t", qn("w:ptab"): "\t", qn("w:cr"): "\n",
    qn("w:noBreakHyphen"): "‑", qn("w:softHyphen"): "\u00ad",
}
_CONTAINERS = {qn(f"w:{name}") for name in ("ins", "moveTo", "sdt", "sdtContent", "smartTag")}
_FIELD_LOSS = "Из полей Word перенесены только сохранённые значения."
_MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
_WPG = "{http://schemas.microsoft.com/office/word/2010/wordprocessingGroup}"
_WPS = "{http://schemas.microsoft.com/office/word/2010/wordprocessingShape}"
_BOOKMARK_NAME = re.compile(r"\w{1,40}")


def _valid_bookmark(name: str) -> bool:
    return name != "_GoBack" and _BOOKMARK_NAME.fullmatch(name) is not None


def document_bookmarks(document: Document) -> set[str]:
    """Index named targets in paragraphs imported as text cells, including forward links."""
    names = document.element.body.xpath(
        ".//w:bookmarkStart[ancestor::w:p and not(ancestor::w:tc or ancestor::w:txbxContent"
        " or ancestor::w:del or ancestor::w:moveFrom)]/@w:name"
    )
    return {str(name) for name in names if _valid_bookmark(name)}


def paragraph_bookmarks(paragraph: Paragraph) -> list[str]:
    """List usable starts of bookmark ranges owned by this paragraph, in order."""
    names = paragraph._p.xpath(
        ".//w:bookmarkStart[not(ancestor::w:txbxContent or ancestor::w:del"
        " or ancestor::w:moveFrom)]/@w:name"
    )
    # XPath attribute values are lxml smart strings. YAML requires native strings.
    return list(dict.fromkeys(str(name) for name in names if _valid_bookmark(name)))


def _escape_line(text: str) -> str:
    text = text.translate(_ESCAPES)
    return _MARKER.sub(r"\1\\\2\3\4", text)


def _whitespace(text: str) -> str:
    """Keep Word indentation and blank lines from starting new Markdown blocks."""
    def encode(match: re.Match) -> str:
        if match[0] == "\n" and match.start() > 0 and match.end() < len(text):
            return "  \n"
        return "".join(f"&#{ord(c)};" for c in match[0])

    return re.sub(r"^[ \t]+|[ \t]+$|\n+", encode, text, flags=re.M)


def escape_text(text: str) -> str:
    """Escape literal Word text, retaining deliberate line breaks."""
    return _whitespace("\n".join(_escape_line(s) for s in text.split("\n")))


def _code_span(text: str) -> str:
    size = max((len(ticks) for ticks in re.findall("`+", text)), default=0) + 1
    fence = "`" * size
    if text.startswith("`") or text.endswith("`"):
        text = f" {text} "
    return fence + text + fence


class _Format(NamedTuple):
    emphasis: str
    strike: bool
    code: bool
    underline: bool
    script: str | None

    @classmethod
    def of(cls, run: Run) -> "_Format":
        # Paragraph properties belong to layout.yaml. Character styles apply to
        # individual runs and direct formatting can explicitly cancel a style.
        style = run.style if run._r.style else None
        font = run.font

        def value(name: str):
            direct = getattr(font, name)
            if direct is None and style is not None:
                return getattr(style.font, name)
            return direct

        style_name = (style.name or "").lower() if style is not None else ""
        code = style_name in {"code", "inline code", "verbatim char", "код"}
        code |= (value("name") or "").lower() in _MONOSPACE
        emphasis = ("**" if value("bold") else "") + ("*" if value("italic") else "")
        script = "sup" if value("superscript") else "sub" if value("subscript") else None
        return cls(
            emphasis, bool(value("strike") or value("double_strike")), code,
            bool(value("underline")), script,
        )

    def apply(self, text: str) -> str:
        # Spaces next to a Markdown delimiter must be outside it.
        core = text.strip()
        if not core:
            if self.underline and text:
                return f"<u>{text.replace(' ', '&#32;')}</u>"
            return text
        prefix = text[:len(text) - len(text.lstrip())]
        suffix = text[len(text.rstrip()):]
        value = _code_span(core) if self.code else _escape_line(core)
        if self.strike:
            value = f"~~{value}~~"
        value = self.emphasis + value + self.emphasis
        if self.underline:
            value = f"<u>{value}</u>"
        if self.script:
            value = f"<{self.script}>{value}</{self.script}>"
        return prefix + value + suffix


class _Fragment(NamedTuple):
    text: str
    fmt: _Format | None  # None marks a complete equation with its delimiters.
    url: str


def _markdown(fragments: list[_Fragment]) -> str:
    pieces = []
    for url, link in groupby(fragments, key=lambda f: f.url):
        parts = []
        for fmt, runs in groupby(link, key=lambda f: f.fmt):
            text = "".join(run.text for run in runs)
            parts.append(text if fmt is None else "\n".join(fmt.apply(line) for line in text.split("\n")))
        label = "".join(parts)
        pieces.append(f"[{label}]({url})" if url else label)
    return _whitespace("".join(pieces))


def _visible_text(markdown: str) -> str:
    """Check ambiguous delimiter boundaries with the actual LMD parser."""
    parts = []
    for node in parse_markdown(markdown).walk():
        if node.type in {"text", "code_inline"}:
            parts.append(node.content)
        elif node.type in {"hardbreak", "softbreak"}:
            parts.append("\n" if node.type == "hardbreak" else " ")
    return "".join(parts)


def _url(
    paragraph: Paragraph, element: _Element, warnings: list[str], bookmarks: set[str] | None = None
) -> str:
    rid = element.get(qn("r:id"))
    anchor = element.get(qn("w:anchor"))
    if not rid and anchor:
        if bookmarks is None:
            bookmarks = document_bookmarks(paragraph.part.package.main_document_part.document)
        if _valid_bookmark(anchor) and anchor in bookmarks:
            return f"#{anchor}"
        _warn(warnings, "У ссылки на отсутствующую или недопустимую закладку сохранён только текст.")
        return ""
    rel = paragraph.part.rels.get(rid)
    if rel and rel.is_external and rel.reltype == RT.HYPERLINK:
        target = rel.target_ref
        if anchor:
            target += "#" + anchor
        try:
            url = urlsplit(target)
            if ((url.scheme in {"http", "https"} and url.hostname)
                    or (url.scheme == "mailto" and url.path)):
                return quote(target, safe="%:/?#@!$&'*+,;=~[]")
        except ValueError:
            pass
    warnings.append("У ссылки с неподдерживаемым адресом сохранён только видимый текст.")
    return ""


def _children(parent: _Element) -> Iterator[_Element]:
    """Word stores the same figure twice. Read one representation at each level."""
    for item in parent:
        if item.tag != _MC + "AlternateContent":
            yield item
            continue
        choice = item.find(_MC + "Choice")
        if choice is None:
            choice = item.find(_MC + "Fallback")
        if choice is not None:
            yield from _children(choice)


def _graphic_parts(node: _Element, warnings: list[str]) -> Iterator[_Element]:
    """Stop at text boxes so nested blips are handled just once by paragraph_events."""
    if node.tag in (qn("w:txbxContent"), qn("a:blip")):
        yield node
        return
    if node.tag in (_WPG + "wgp", _WPG + "grpSp", qn("a:grpSp")):
        _warn(warnings, "Группы фигур разделены на изображения и текст в порядке записи Word.")
    found = False
    for child in _children(node):
        for part in _graphic_parts(child, warnings):
            found = True
            yield part
    if not found and node.tag in (qn("w:drawing"), qn("w:pict"), _WPS + "wsp"):
        _warn(warnings, "Пропущены графические элементы Word без изображения и текста.")


def _warn(warnings: list[str], message: str) -> None:
    if message not in warnings:
        warnings.append(message)


def _textbox_events(
    node: _Element, parent: Paragraph, warnings: list[str], bookmarks: set[str] | None,
    root: Path | None,
) -> Iterator[tuple[str, str]]:
    """Reflow the contents of one floating text box in the main text stream."""
    _warn(warnings, "Текст рамок перенесён в основной текст без исходного позиционирования.")

    def paragraphs(root: _Element) -> Iterator[Paragraph]:
        for element in _children(root):
            if element.tag == qn("w:p"):
                yield Paragraph(element, parent)
            elif element.tag in _CONTAINERS or element.tag in (qn("w:tbl"), qn("w:tr"), qn("w:tc")):
                if element.tag == qn("w:tbl"):
                    _warn(warnings, "Таблицы внутри текстовых рамок преобразованы в абзацы.")
                yield from paragraphs(element)

    lines = []
    for paragraph in paragraphs(node):
        for kind, value in paragraph_events(paragraph, warnings, bookmarks, root=root):
            if kind == "text":
                lines.append(value)
            else:
                if lines:
                    yield "textbox", "\n\n".join(lines)
                    lines.clear()
                yield kind, value
    if lines:
        yield "textbox", "\n\n".join(lines)


def paragraph_events(
    paragraph: Paragraph, warnings: list[str], bookmarks: set[str] | None = None,
    *, root: Path | None = None, plain: bool = False,
) -> list[tuple[str, str]]:
    """Keep drawings and explicit page breaks at their positions, even inside one run."""
    events = []
    fragments: list[_Fragment] = []
    instruction: list[bool] = []

    def warn(message: str) -> None:
        _warn(warnings, message)

    def flush() -> None:
        if fragments:
            if plain:
                value = "".join(f.text if f.fmt is None else f.text.replace("$", r"\$") for f in fragments)
                events.append(("text", value))
                fragments.clear()
                return
            markdown = _markdown(fragments)
            if any(f.url or (f.fmt and any(f.fmt)) for f in fragments):
                literal = "".join(f.text for f in fragments if f.fmt is not None)
                if _visible_text(markdown) != literal:
                    warn("Для сохранения текста абзаца упрощено его выделение в Markdown.")
                    markdown = _whitespace("".join(
                        f.text if f.fmt is None else _escape_line(f.text) for f in fragments
                    ))
            events.append(("text", markdown))
            fragments.clear()

    def graphic(item: _Element, url: str) -> None:
        if url:
            warn("Гиперссылка на изображении пропущена.")
        for part in _graphic_parts(item, warnings):
            if part.tag == qn("w:txbxContent"):
                for event in _textbox_events(part, paragraph, warnings, bookmarks, root):
                    flush()
                    events.append(event)
            elif rid := part.get(qn("r:embed")):
                flush()
                events.append(("image", rid))
            else:
                warn("Пропущен рисунок без встроенного изображения.")

    def equation(item: _Element, url: str) -> None:
        if any(instruction):
            return
        if item.tag == qn("m:oMathPara"):
            for child in item.findall(qn("m:oMath")):
                latex = equation_source(child, root, warnings)
                if inline_display(paragraph._p):
                    fragments.append(_Fragment("$" + latex + "$", None, url))
                elif plain:
                    if fragments and fragments[-1].fmt is None:
                        fragments.append(_Fragment("\n", _Format("", False, False, False, None), ""))
                    fragments.append(_Fragment("$$" + latex + "$$", None, ""))
                else:
                    flush()
                    events.append(("formula", latex))
        else:
            latex = equation_source(item, root, warnings)
            fragments.append(_Fragment("$" + latex + "$", None, url))

    def read_run(element: _Element, url: str) -> None:
        fmt = _Format.of(Run(element, paragraph))
        for item in _children(element):
            if item.tag == qn("w:fldChar"):
                boundary = item.get(qn("w:fldCharType"))
                if boundary == "begin":
                    warn(_FIELD_LOSS)
                    instruction.append(True)
                elif instruction and boundary == "separate":
                    instruction[-1] = False
                elif instruction and boundary == "end":
                    instruction.pop()
                continue
            if any(instruction):
                continue
            if item.tag == qn("w:t"):
                text = item.text or ""
            elif item.tag in (qn("m:oMath"), qn("m:oMathPara")):
                equation(item, url)
                continue
            elif item.tag in _TEXT:
                text = _TEXT[item.tag]
            elif item.tag == qn("w:br"):
                kind = item.get(qn("w:type"))
                if kind in ("page", "column"):
                    flush()
                    events.append((f"{kind}_break", ""))
                    continue
                text = "\n"
            elif item.tag in (qn("w:drawing"), qn("w:pict"), qn("w:txbxContent")):
                graphic(item, url)
                continue
            else:
                # Word field instructions and pagination hints have no visible text.
                if item.tag in (qn("w:object"), qn("w:sym")):
                    warn("Пропущен встроенный объект или специальный символ Word.")
                if item.tag in (qn("w:footnoteReference"), qn("w:endnoteReference")):
                    warn("Сноски Word пропущены.")
                continue
            if text:
                fragments.append(_Fragment(text, fmt, url))

    def walk(parent: _Element, url: str = "") -> None:
        for item in _children(parent):
            if item.tag == qn("w:r"):
                read_run(item, url)
            elif item.tag in (qn("w:drawing"), qn("w:pict"), qn("w:txbxContent")):
                graphic(item, url)
            elif item.tag == qn("w:hyperlink"):
                walk(item, _url(paragraph, item, warnings, bookmarks))
            elif item.tag == qn("w:fldSimple"):
                warn(_FIELD_LOSS)
                walk(item, url)
            elif item.tag in _CONTAINERS:
                walk(item, url)
            elif item.tag in (qn("m:oMath"), qn("m:oMathPara")):
                equation(item, url)

    walk(paragraph._p)
    flush()
    return events


def _val(parent: _Element | None, path: str) -> str | None:
    node = parent.find(path, nsmap) if parent is not None else None
    return None if node is None else node.get(qn("w:val"))


def _num_props(paragraph: Paragraph):
    """First direct numbering, then the nearest paragraph style and its bases."""
    yield paragraph._p.find("w:pPr/w:numPr", nsmap), ""
    style = paragraph.style
    seen = set()
    while style is not None and style.style_id not in seen:
        seen.add(style.style_id)
        yield style.element.find("w:pPr/w:numPr", nsmap), style.name or ""
        style = style.base_style


def list_info(paragraph: Paragraph) -> tuple[bool, int, int, str] | None:
    """Return ordered, zero-based nesting depth, initial counter and list identity."""
    num_id = level = builtin = None
    for props, name in _num_props(paragraph):
        num_id = num_id or _val(props, "w:numId")
        level = level or _val(props, "w:ilvl")
        builtin = builtin or re.fullmatch(r"List (Number|Bullet)(?: ([1-9]))?", name, re.I)
        if num_id and level:
            break

    if num_id == "0":  # Explicitly cancel numbering inherited from a style.
        return None
    if not num_id and not builtin:
        return None

    ordered = not builtin or builtin[1].lower() == "number"
    depth = int(builtin[2] or 1) - 1 if builtin else 0
    if level and level.isdecimal():
        depth = min(int(level), 8)
    if not num_id or not num_id.isdecimal():
        return ordered, depth, 1, f"style:{paragraph.style.name}"

    key = f"num:{num_id}"
    try:
        root = paragraph.part.part_related_by(RT.NUMBERING).element
        num = root.num_having_numId(int(num_id))
    except KeyError:
        return ordered, depth, 1, key

    abstract_id = _val(num, "w:abstractNumId")
    if not abstract_id or not abstract_id.isdecimal():
        return ordered, depth, 1, key

    # Word's List Bullet 2 uses an independent single-level definition at ilvl=0.
    abstract = root.find(f'w:abstractNum[@w:abstractNumId="{abstract_id}"]', nsmap)
    definition = None
    if abstract is not None:
        definition = abstract.find(f'w:lvl[@w:ilvl="{depth}"]', nsmap)
        if definition is None:
            definition = abstract.find('w:lvl[@w:ilvl="0"]', nsmap)
    override = num.find(f'w:lvlOverride[@w:ilvl="{depth}"]', nsmap)
    if override is None and definition is not None and definition.get(qn("w:ilvl")) == "0":
        override = num.find('w:lvlOverride[@w:ilvl="0"]', nsmap)
    fmt = _val(override, "w:lvl/w:numFmt") or _val(definition, "w:numFmt")
    if fmt == "none":
        return None
    if fmt:
        ordered = fmt != "bullet"
    start = (_val(override, "w:startOverride") or _val(override, "w:lvl/w:start")
             or _val(definition, "w:start") or "1")
    return ordered, depth, int(start) if start.isdecimal() else 1, key
