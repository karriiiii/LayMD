"""Local formatting overrides applied to ordinary, independently rendered LMD cells."""

from __future__ import annotations

from copy import deepcopy
from dataclasses import dataclass, field
from itertools import pairwise
from typing import TYPE_CHECKING

from docx.document import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph
from pydantic import Field

from .document_properties import apply_document, capture_document, encode_properties, validate_document
from .drawing_properties import apply_drawings, capture_drawings, validate_drawings
from .errors import LmdError
from .importer.blocks import body_sections
from .importer.paragraphs import paragraph_bookmarks, paragraph_events
from .loader.markdown import parse_markdown
from .models.layout import Name, Schema, Version
from .page_properties import apply_pages, capture_pages, validate_pages
from .paragraph_properties import Digest, Index, Palette, ParagraphProperties, fingerprint, signature
from .table_properties import (
    apply_paragraph_breaks, apply_table, capture_paragraph_breaks, capture_table,
    validate_paragraph_breaks, validate_table_properties,
)

if TYPE_CHECKING:
    from .loader.resolver import Project


class Address(Schema):
    cell: Name
    index: Index


@dataclass
class RenderTrace:
    """Track the actual output of each renderer, including captions and list items."""

    names: list[str] = field(default_factory=list)
    zones: list[list[Address]] = field(default_factory=list)
    boundaries: list = field(default_factory=list)
    elements: dict[tuple[str, int], object] = field(default_factory=dict)
    styles: dict[str, str] = field(default_factory=dict)

    def start(self, active, styles):
        self.names.append(active)
        self.zones.append([])
        # XML prefixes and whitespace vary across python-docx/lxml versions.
        self.styles = {style.style_id: fingerprint([role, encode_properties(style.element.pPr),
                                                    encode_properties(style.element.rPr)])
                       for role, style in styles.items()}

    def section(self, active, boundary):
        self.names.append(active)
        self.zones.append([])
        self.boundaries.append(boundary)

    def record(self, cell, node, stop):
        index = 0
        while node is not stop:
            self.elements[cell, index] = node
            self.zones[-1].append(Address(cell=cell, index=index))
            index += 1
            node = node.getnext()

    def find(self, ref: Address):
        return self.elements.get((ref.cell, ref.index))


class Group(Schema):
    refs: list[Address] = Field(min_length=1)
    paragraph: ParagraphProperties
    drawings: dict = Field(default_factory=dict)
    shape: Digest | None = None
    join_breaks: bool = False


class Grid(Schema):
    ref: Address
    properties: dict
    paragraphs: list[ParagraphProperties]
    breaks: dict = Field(default_factory=dict)


class Boundary(Schema):
    name: Name
    occurrence: Index
    paragraph: ParagraphProperties
    after: Address | None = None


class Contents(Schema):
    """A Word table-of-contents control around the linked, editable paragraphs."""

    refs: list[Address] = Field(min_length=1)
    control_id: int | None = Field(default=None, ge=-(2**31), lt=2**31)

    def wrap(self, trace: RenderTrace, document: Document) -> None:
        nodes = [trace.find(ref) for ref in self.refs]
        if not _adjacent(nodes) or any(n.tag != qn("w:p") or n.getparent() is not document.element.body
                                       or n.xpath("./w:pPr/w:sectPr") for n in nodes):
            return
        control = OxmlElement("w:sdt")
        props = OxmlElement("w:sdtPr")
        if self.control_id is not None:
            item = OxmlElement("w:id")
            item.set(qn("w:val"), str(self.control_id))
            props.append(item)
        obj = OxmlElement("w:docPartObj")
        gallery = OxmlElement("w:docPartGallery")
        gallery.set(qn("w:val"), "Table of Contents")
        obj.extend([gallery, OxmlElement("w:docPartUnique")])
        props.append(obj)
        content = OxmlElement("w:sdtContent")
        control.extend([props, content])
        nodes[0].addprevious(control)
        content.extend(nodes)


def _table_text(table: Table) -> list[Paragraph]:
    return [Paragraph(node, table) for node in table._tbl.xpath("./w:tr/w:tc/w:p")]


def _numbering(project: Project) -> dict[str, str]:
    """Changing a named list in layout.yaml should override its imported counters."""
    return {
        cell.id: fingerprint([ref.model_dump(), [level.model_dump() for level in project.layout.numbering[ref.id]]])
        for cell in project.manifest.cells if cell.type == "text" and (ref := cell.numbering)
    }


def _count(block: Paragraph | Table, math: bool) -> int:
    if isinstance(block, Table) or not block._p.xpath(
        ".//w:drawing | .//w:pict | .//w:br[@w:type='column' or @w:type='page'] | ./m:oMathPara"
    ):
        return 1
    # This is the same event stream used by the importer. A single Word drawing
    # may have become several editable pictures and Markdown text boxes.
    events = paragraph_events(block, [])
    extra = bool(events and paragraph_bookmarks(block)
                 and not any(kind in ("text", "formula") for kind, _ in events))
    return max(1, extra + sum(len(parse_markdown(value, math=math).children) if kind == "textbox" else 1
                              for kind, value in events))


def _adjacent(nodes) -> bool:
    return all(node is not None and node.getparent() is not None for node in nodes) and all(
        a.getnext() is b for a, b in pairwise(nodes)
    )


def _join(paragraphs: list[Paragraph]) -> Paragraph:
    """Put column/page breaks back inside their paragraph without rebuilding runs."""
    host = paragraphs[0]
    for part in paragraphs[1:]:
        host._p.extend([child for child in part._p if child.tag != qn("w:pPr")])
        part._p.getparent().remove(part._p)
    return host


class Formatting(Schema):
    schema_version: Version
    document: dict
    pages: dict
    numbering: dict[str, Digest] = Field(default_factory=dict)
    paragraph_styles: list[list] = Field(default_factory=list)
    run_styles: list[list] = Field(default_factory=list)
    groups: list[Group] = Field(default_factory=list)
    tables: list[Grid] = Field(default_factory=list)
    boundaries: list[Boundary] = Field(default_factory=list)
    contents: list[Contents] = Field(default_factory=list)

    def check(self) -> None:
        validate_document(self.document)
        validate_pages(self.pages)
        palette = Palette(self.paragraph_styles, self.run_styles)
        used = set()
        for group in self.groups:
            palette.check(group.paragraph)
            validate_drawings(group.drawings)
            if (group.drawings and (group.drawings["count"] != len(group.refs) or group.join_breaks)
                    or len(group.refs) > 1 and not (group.join_breaks or group.drawings)
                    or bool(group.drawings or group.join_breaks) != bool(group.shape)):
                raise LmdError("Некорректная группа абзацев в formatting")
            for ref in group.refs:
                key = (ref.cell, ref.index)
                if key in used:
                    raise LmdError("Повтор адреса абзаца в formatting")
                used.add(key)
        for table in self.tables:
            validate_paragraph_breaks(table.breaks)
            validate_table_properties(table.properties)
            for props in table.paragraphs:
                palette.check(props)
        for boundary in self.boundaries:
            palette.check(boundary.paragraph)
        for toc in self.contents:
            if len({(r.cell, r.index) for r in toc.refs}) != len(toc.refs):
                raise LmdError("Повтор адреса абзаца оглавления в formatting")

    @classmethod
    def capture(cls, original: Document, generated: Document, trace: RenderTrace,
                project: Project, warnings: list[str]) -> Formatting:
        result = cls(schema_version=1, document=capture_document(original),
                     numbering=_numbering(project),
                     pages=capture_pages(original, trace.names, project, warnings))
        palette = Palette(result.paragraph_styles, result.run_styles)
        boundaries = original.element.body.xpath(".//w:p[w:pPr/w:sectPr]")
        toc = {}
        for control in original.element.body.xpath(
            './w:sdt[w:sdtPr/w:docPartObj/w:docPartGallery/@w:val="Table of Contents"]/w:sdtContent'
        ):
            if len(control) and all(n.tag == qn("w:p") for n in control):
                toc[control] = []
        for index, blocks in enumerate(body_sections(original, warnings)):
            if index >= len(trace.zones):
                break
            refs = trace.zones[index]
            sizes = [_count(block, project.manifest.math) for block in blocks]
            if blocks and sum(sizes) != len(refs):
                warnings.append(f"Раздел {index + 1}. Число блоков изменилось, применены стили LMD.")
            else:
                offset = 0
                for block, size in zip(blocks, sizes, strict=True):
                    result._capture_block(block, refs[offset:offset + size], trace, generated, palette, warnings)
                    if isinstance(block, Paragraph) and size == 1 and block._p.getparent() in toc:
                        toc[block._p.getparent()].append(refs[offset])
                    offset += size
            if index < min(len(boundaries), len(trace.boundaries)):
                node = boundaries[index]
                name = trace.names[index]
                after = (refs[-1] if blocks and refs and isinstance(blocks[-1], Paragraph)
                         and blocks[-1]._p is node else None)
                result.boundaries.append(Boundary(
                    name=name, occurrence=trace.names[:index].count(name), after=after,
                    paragraph=palette.capture(Paragraph(node, original),
                                              Paragraph(trace.boundaries[index], generated), trace.styles),
                ))
        for node, items in toc.items():
            if len(items) == len(node):
                item = node.getparent().find(qn("w:sdtPr") + "/" + qn("w:id"))
                value = int(item.get(qn("w:val"))) if item is not None else None
                result.contents.append(Contents(refs=items, control_id=value))
        return result

    def _capture_block(self, block, refs, trace, generated, palette, warnings):
        nodes = [trace.find(ref) for ref in refs]
        if isinstance(block, Table) and nodes[0].tag == qn("w:tbl"):
            table = Table(nodes[0], generated)
            breaks = capture_paragraph_breaks(block, table)
            apply_paragraph_breaks(table, breaks)
            source, output = _table_text(block), _table_text(table)
            paragraphs = []
            if len(source) == len(output):
                paragraphs = [palette.capture(a, b, trace.styles) for a, b in zip(source, output, strict=True)]
            else:
                warnings.append(f"{refs[0].cell}. Для текста таблицы использованы стили LMD.")
            self.tables.append(Grid(ref=refs[0], properties=capture_table(block, table),
                                    breaks=breaks, paragraphs=paragraphs))
            return
        if not isinstance(block, Paragraph) or any(node.tag != qn("w:p") for node in nodes):
            warnings.append(f"{refs[0].cell}. Тип блока изменился, применены стили LMD.")
            return
        paragraphs = [Paragraph(node, generated) for node in nodes]
        drawings = capture_drawings(block, paragraphs)
        if not drawings and block._p.xpath(".//w:drawing | .//w:pict"):
            warnings.append(f"{refs[0].cell}. Для сложного рисунка использовано представление LMD.")
            return
        join = len(nodes) > 1 and not drawings
        shape = None
        if join or drawings:
            shape = fingerprint([signature(p, trace.styles) for p in paragraphs])
        if join:
            # Work on a temporary host. Do not mutate the independent rendering.
            host = Paragraph(deepcopy(nodes[0]), generated)
            for node in nodes[1:]:
                host._p.extend([deepcopy(n) for n in node if n.tag != qn("w:pPr")])
        else:
            host = paragraphs[drawings.get("main", 0)]
        props = palette.capture(block, host, trace.styles)
        self.groups.append(Group(refs=refs, paragraph=props, drawings=drawings, shape=shape, join_breaks=join))

    def apply(self, document: Document, project: Project, trace: RenderTrace) -> None:
        # Compare against the live generated styles before resolving conflicting
        # IDs in the imported styles and numbering definitions.
        palette = Palette(self.paragraph_styles, self.run_styles)
        current = _numbering(project)
        changed_lists = {key for key in self.numbering.keys() | current.keys()
                         if self.numbering.get(key) != current.get(key)}
        matches = []
        grids = []
        for group in self.groups:
            if any(ref.cell in changed_lists for ref in group.refs):
                continue
            nodes = [trace.find(ref) for ref in group.refs]
            if not _adjacent(nodes) or any(n.tag != qn("w:p") for n in nodes):
                continue
            paragraphs = [Paragraph(node, document) for node in nodes]
            if group.shape and fingerprint([signature(p, trace.styles) for p in paragraphs]) != group.shape:
                continue
            if group.join_breaks:
                host = _join(paragraphs)
            else:
                host = paragraphs[group.drawings.get("main", 0)]
            if signature(host, trace.styles) == group.paragraph.generated:
                matches.append((host, group.paragraph, paragraphs, group.drawings))
        for grid in self.tables:
            node = trace.find(grid.ref)
            if node is None or node.tag != qn("w:tbl"):
                continue
            table = Table(node, document)
            grids.append((table, grid.properties))
            apply_paragraph_breaks(table, grid.breaks)
            paragraphs = _table_text(table)
            if len(paragraphs) == len(grid.paragraphs):
                for p, style in zip(paragraphs, grid.paragraphs, strict=True):
                    if signature(p, trace.styles) == style.generated:
                        matches.append((p, style, [], {}))
        apply_document(document, self.document)
        for host, style, paragraphs, drawings in matches:
            palette.apply(host, style)
            if drawings:
                apply_drawings(paragraphs, drawings)
        for table, properties in grids:
            apply_table(table, properties)
        saved = {(b.name, b.occurrence): b for b in self.boundaries}
        for i, node in enumerate(trace.boundaries):
            name = trace.names[i]
            boundary = saved.get((name, trace.names[:i].count(name)))
            if boundary is None:
                continue
            previous = node.getprevious()
            if (boundary.after and trace.find(boundary.after) is previous and previous is not None
                    and previous.tag == qn("w:p")):
                previous.get_or_add_pPr().append(node.pPr.sectPr)
                node.getparent().remove(node)
            else:
                palette.apply(Paragraph(node, document), boundary.paragraph)
        apply_pages(document, trace.names, project, self.pages)
        for toc in self.contents:
            toc.wrap(trace, document)
