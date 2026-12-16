"""Paragraph and character formatting independent of Word text and package IDs."""

from __future__ import annotations

import json
from collections import deque
from copy import deepcopy
from hashlib import sha256
from typing import Annotated

from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph
from pydantic import Field

from .document_properties import decode_properties, encode_properties
from .errors import LmdError
from .models.layout import Schema
from .word_text import _digest, _restore_span

Index = Annotated[int, Field(ge=0)]
Digest = Annotated[str, Field(pattern="^[a-f0-9]{32}$")]
Revision = Annotated[str, Field(pattern="^[a-fA-F0-9]{8}$")]
_REVISION_ATTRS = ("rsidR", "rsidRPr", "rsidRDefault", "rsidP")


def _revision(node) -> dict[str, str]:
    # Word uses formatting revision boundaries when combining adjacent runs
    # for line justification, even with change tracking turned off.
    return {k: value for k in _REVISION_ATTRS if (value := node.get(qn("w:" + k)))}


def _apply_revision(node, attributes: dict[str, str]) -> None:
    for name, value in attributes.items():
        node.set(qn("w:" + name), value)


def fingerprint(value) -> str:
    data = json.dumps(value, ensure_ascii=False, sort_keys=True, separators=(",", ":"))
    return sha256(data.encode()).hexdigest()[:32]


def _runs(p: Paragraph):
    return p._p.xpath("./w:r | ./w:hyperlink/w:r")


def signature(p: Paragraph, styles: dict[str, str]) -> str:
    """Only the generated formatting matters. Literal text and asset bytes can change."""
    props = encode_properties(p._p.pPr)
    marks = [encode_properties(r.rPr) for r in _runs(p) if r.text]
    return fingerprint([
        styles.get(p._p.style), props, marks,
        p._p.xpath(".//w:br/@w:type"), p._p.xpath(".//wp:extent/@cx | .//wp:extent/@cy"),
        len(p._p.xpath(".//m:oMath")), len(p._p.xpath("./w:hyperlink")),
    ])


class Span(Schema):
    length: int = Field(ge=1, le=2**31 - 1)
    digest: str = Field(pattern="^[a-f0-9]{10}$")
    style: Index | None
    revision: dict[str, Revision] = Field(default_factory=dict)


class ParagraphProperties(Schema):
    generated: Digest
    style: Index | None
    spans: list[Span]
    revision: dict[str, Revision] = Field(default_factory=dict)
    point_bookmarks: dict[str, Index] = Field(default_factory=dict)
    link_history: list[Index] = Field(default_factory=list)
    math: dict = Field(default_factory=dict)


def _point_bookmarks(p: Paragraph) -> dict[str, int]:
    """Remember collapsed ranges by name and position amongst content elements."""
    marks = {}
    position = 0
    for node in p._p:
        if node.tag == qn("w:bookmarkStart"):
            end = node.getnext()
            if (end is not None and end.tag == qn("w:bookmarkEnd")
                    and end.get(qn("w:id")) == node.get(qn("w:id"))):
                marks[node.get(qn("w:name"))] = position
        elif node.tag not in (qn("w:bookmarkEnd"), qn("w:pPr")):
            position += 1
    return marks


def _restore_links(p: Paragraph, props: ParagraphProperties) -> None:
    visited = set(props.link_history)
    for index, link in enumerate(p._p.xpath("./w:hyperlink")):
        if index in visited:
            link.set(qn("w:history"), "1")
    if not props.point_bookmarks:
        return
    ends = {end.get(qn("w:id")): end for end in p._p.xpath("./w:bookmarkEnd")}
    content = p._p.xpath("./*[not(self::w:pPr or self::w:bookmarkStart or self::w:bookmarkEnd)]")
    for start in p._p.xpath("./w:bookmarkStart"):
        position = props.point_bookmarks.get(start.get(qn("w:name")))
        end = ends.get(start.get(qn("w:id")))
        if position is None or end is None:
            continue
        if position < len(content):
            content[position].addprevious(start)
        else:
            p._p.append(start)
        start.addnext(end)


class Palette:
    """Index repeated properties once, then copy their decoded nodes on application."""

    def __init__(self, paragraphs: list, runs: list):
        self.data = {"pPr": paragraphs, "rPr": runs}
        self.ids = {"pPr": {}, "rPr": {}}
        self.nodes = {tag: [decode_properties(tag, entry) for entry in entries]
                      for tag, entries in self.data.items()}

    def _add(self, node) -> int | None:
        if node is None:
            return None
        tag = "pPr" if node.tag == qn("w:pPr") else "rPr"
        value = encode_properties(node)
        key = fingerprint(value)
        if key not in self.ids[tag]:
            self.ids[tag][key] = len(self.data[tag])
            self.data[tag].append(value)
        return self.ids[tag][key]

    def capture(self, original: Paragraph, generated: Paragraph, styles: dict) -> ParagraphProperties:
        spans = []
        if original.text == generated.text:
            for run in _runs(original):
                if text := run.text:
                    spans.append(Span(length=len(text), digest=_digest(text), style=self._add(run.rPr),
                                      revision=_revision(run)))
        props = ParagraphProperties(generated=signature(generated, styles),
                                    style=self._add(original._p.pPr), spans=spans,
                                    revision=_revision(original._p))
        points = _point_bookmarks(original)
        props.point_bookmarks = {name: points[name] for name in generated._p.xpath("./w:bookmarkStart/@w:name")
                                 if name in points}
        props.link_history = [i for i, link in enumerate(original._p.xpath("./w:hyperlink"))
                              if link.get(qn("w:history")) in ("1", "true", "on")]
        if original._p.xpath(".//m:oMath"):
            from .math_properties import capture_math

            props.math = capture_math(original, generated)
        return props

    def check(self, props: ParagraphProperties) -> None:
        if (any(key not in _REVISION_ATTRS for key in props.revision)
                or any(key not in _REVISION_ATTRS for span in props.spans for key in span.revision)):
            raise LmdError("Неизвестный атрибут форматирования Word")
        if (props.style is not None and props.style >= len(self.nodes["pPr"])) or any(
            s.style is not None and s.style >= len(self.nodes["rPr"]) for s in props.spans
        ):
            raise LmdError("Неизвестный индекс свойств абзаца или текста")
        if props.math:
            from .math_properties import validate_math

            validate_math(props.math)

    def apply(self, p: Paragraph, props: ParagraphProperties) -> None:
        _apply_revision(p._p, props.revision)
        old = p._p.pPr
        sect = old.sectPr if old is not None else None
        if old is not None:
            p._p.remove(old)
        if props.style is not None:
            p._p.insert(0, deepcopy(self.nodes["pPr"][props.style]))
        if sect is not None:
            p._p.get_or_add_pPr().append(sect)
        if props.spans:
            self._format_runs(p, props.spans)
        _restore_links(p, props)
        if props.math:
            from .math_properties import apply_math

            apply_math(p, props.math)

    def _format_runs(self, p: Paragraph, spans: list[Span]) -> None:
        # A Markdown run may span several Word styles, or split one style across a
        # hyperlink and plain text. Split in place to retain links, equations and tabs.
        stamps = [(span.length, span.digest) for span in spans]
        pieces = _restore_span(stamps, p.text)
        lengths = deque((len(piece), s) for piece, s in zip(pieces, spans, strict=True) if piece)
        for run in _runs(p):
            text = run.text
            if not text:
                continue
            offset = 0
            while offset < len(text):
                size, span = lengths.popleft()
                end = min(offset + size, len(text))
                new = OxmlElement("w:r")
                new.text = text[offset:end]
                _apply_revision(new, span.revision)
                if span.style is not None:
                    new.insert(0, deepcopy(self.nodes["rPr"][span.style]))
                run.addprevious(new)
                if offset + size > end:
                    lengths.appendleft((offset + size - end, span))
                offset = end
            run.getparent().remove(run)
