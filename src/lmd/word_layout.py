"""Bind an empty Word layout to the editable content of an LMD project."""

import json
from collections import Counter, defaultdict, deque
from dataclasses import dataclass
from hashlib import sha256
from pathlib import Path
from typing import Annotated

from docx.document import Document
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph
from pydantic import Field

from .equations import equation_source
from .errors import LmdError
from .loader.resolver import Project
from .models.layout import Schema
from .models.manifest import ImageCell, TableCell, TextCell
from .word_text import BLOCK_BREAK, EQUATION, fill_paragraph, math_text, strip_paragraph

_DIRECTORY = "word-layout"
_PORTABLE = (
    "Для переноса оформления вызовите lmd portable на версии проекта до изменения структуры. "
    "Для сборки только по layout.yaml укажите word_layout: false в manifest.yaml."
)
_MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
_SEPARATORS = {"math_inline": EQUATION, "hardbreak": "\n", "softbreak": " "}
Digest = Annotated[str, Field(pattern=r"^[0-9a-f]{64}$")]


class Binding(Schema):
    paragraph: int = Field(ge=0)
    slot: int = Field(ge=0)
    runs: str
    lines: list[Annotated[int, Field(ge=0)] | None] = Field(default_factory=list)


class LayoutIndex(Schema):
    version: int = Field(ge=1, le=2)
    structure: Digest
    parts: dict[str, Digest]
    media: dict[str, str]
    bindings: list[Binding]
    equations: list[Digest] = Field(default_factory=list)


def _content(project: Project) -> tuple[list[str], str]:
    """Stable text slots and a fingerprint of everything that affects their meaning."""
    values: list[str] = []
    structure = [project.layout.model_dump(mode="json")]
    captions = Counter()

    def add(value: str):
        # Empty paragraphs remain present in the Word XML. A transition to/from
        # empty must invalidate the mapping instead of shifting the next slot.
        structure.append(bool(value))
        if value:
            values.append(value)

    for cell in project.manifest.cells:
        structure.append(cell.model_dump(mode="json", exclude={"content", "source", "data", "caption", "latex"}))
        if isinstance(cell, TextCell):
            for node in project.markdown[cell.id].walk():
                if node.type not in ("root", "inline"):
                    structure.append([node.type, node.tag, node.attrs])
                if node.type == "inline":
                    add("".join(
                        _SEPARATORS.get(n.type, n.content) for n in node.walk()
                        if n.type in _SEPARATORS or n.type in ("text", "code_inline")
                    ))
                elif node.type in ("fence", "code_block"):
                    add(node.content.removesuffix("\n"))
        elif isinstance(cell, (TableCell, ImageCell)):
            kind = "table" if isinstance(cell, TableCell) else "figure"
            if cell.caption:
                captions[kind] += 1
                template = getattr(project.layout.captions, kind).template
                add(template.format(index=captions[kind], title=cell.caption))
            if isinstance(cell, TableCell):
                data = project.tables[cell.id]
                structure.append(data.model_dump(exclude={"headers", "rows"}))
                for group in (data.headers, data.rows):
                    structure.append(len(group))
                    for row in group:
                        structure.append(len(row))
                        for entry in row:
                            structure.append(entry.model_dump(exclude={"text"}))
                            text = str(entry.text if entry.text is not None else "")
                            if text in project.table_parts:
                                parts = project.table_parts[text]
                                if any(kind != "text" for kind, _ in parts):
                                    structure.append([kind for kind, _ in parts])
                                text = "".join(
                                    value if kind == "text" else EQUATION if kind == "math_inline" else ""
                                    for kind, value in parts
                                )
                            for line in text.split("\n"):
                                add(line)
            else:
                structure.append(sha256(project.images[cell.id]).hexdigest())
    fingerprint = json.dumps(structure, sort_keys=True, ensure_ascii=False, separators=(",", ":"))
    return values, sha256(fingerprint.encode()).hexdigest()


def _match(document: Document, texts: list[str]) -> list[Binding]:
    # Match by occurrence, not by unique string. Word stores a second copy of
    # drawing labels inside mc:Fallback. It must follow edits to the first one.
    available = defaultdict(deque)
    for i, text in enumerate(texts):
        available[text].append(i)
    alternatives = defaultdict(lambda: defaultdict(deque))
    bindings = []
    for i, element in enumerate(document.element.body.iter(qn("w:p"))):
        paragraph = Paragraph(element, document)
        value = math_text(element) if element.xpath(".//m:oMath") else paragraph.text
        if not value:
            continue
        # Imported text on opposite sides of a page/column break occupies two
        # Markdown cells. Table paragraphs use separate slots for manual breaks.
        separator = None
        if element.xpath("ancestor::w:tc"):
            if "\n" in value:
                separator = "\n"
        elif element.xpath("./w:r/w:br[@w:type='page' or @w:type='column']"):
            value = math_text(element, breaks=True)
            separator = BLOCK_BREAK
        if separator:
            if not value.strip(separator):
                continue
            slots = []
            for line in value.split(separator):
                if line and not available[line]:
                    raise LmdError(f"Нет соответствия для фрагмента абзаца Word {i+1}.")
                slots.append(available[line].popleft() if line else None)
            spec = strip_paragraph(element, value)
            if spec is None:
                raise LmdError(f"Неподдерживаемая структура абзаца Word {i+1}.")
            first = next(slot for slot in slots if slot is not None)
            bindings.append(Binding(paragraph=i, slot=first, lines=slots, runs=spec))
            continue
        choice = next(element.iterancestors(_MC + "Choice"), None)
        fallback = next(element.iterancestors(_MC + "Fallback"), None)
        if fallback is not None and fallback.getparent().find(_MC + "Choice") is not None:
            candidates = alternatives[fallback.getparent()][value]
        else:
            candidates = available[value]
        if not candidates:
            raise LmdError(f"Нет однозначного соответствия для абзаца Word {i+1}. "
                           "Повторите импорт без --preserve-word.")
        slot = candidates.popleft()
        if choice is not None:
            alternatives[choice.getparent()][value].append(slot)
        spec = strip_paragraph(element, value)
        if spec is None:
            raise LmdError(f"Неподдерживаемая структура текста в абзаце Word {i+1}.")
        bindings.append(Binding(paragraph=i, slot=slot, runs=spec))
    if any(available.values()) or any(n.text for n in document.element.body.iter(qn("w:t"))):
        raise LmdError("Часть текста нельзя сопоставить с разметкой Word. "
                       "Повторите импорт без --preserve-word.")
    return bindings


def _equation_hash(value: str) -> str:
    return sha256(value.encode("utf-8")).hexdigest()


def _bind_equations(document: Document, project: Project) -> list[str]:
    """Verify document order before using positional bindings for formula edits."""
    originals = [equation_source(e) for e in document.element.body.iter(qn("m:oMath"))]
    if originals != project.equations.order:
        raise LmdError("Не удалось сопоставить формулы Word. Повторите импорт без --preserve-word.")
    return [_equation_hash(source) for source in originals]


@dataclass
class WordLayout:
    index: LayoutIndex
    parts: dict[str, bytes]

    @classmethod
    def capture(cls, document: Document, project: Project) -> "WordLayout":
        """Strip ordinary body text, preserving original math for unedited slots."""
        from .word_parts import split_parts

        texts, digest = _content(project)
        equations = _bind_equations(document, project)
        bindings = _match(document, texts)
        parts, media = split_parts(document, project.images)
        index = LayoutIndex(
            version=2, structure=digest, media=media, bindings=bindings, equations=equations,
            parts={name: sha256(data).hexdigest() for name, data in parts.items()},
        )
        return cls(index, parts)

    def write(self, root: Path) -> None:
        folder = root / _DIRECTORY
        folder.mkdir()
        for name, data in self.parts.items():
            path = folder / name
            path.parent.mkdir(parents=True, exist_ok=True)
            path.write_bytes(data)
        (folder / "index.json").write_text(self.index.model_dump_json(indent=2), encoding="utf-8")

    @classmethod
    def read(cls, root: Path) -> "WordLayout":
        folder = root / _DIRECTORY

        def read_file(name: str) -> bytes:
            path = (folder / name).resolve()
            if not path.is_relative_to(folder) or not path.is_file():
                raise LmdError(f"Недопустимый или отсутствующий файл разметки Word {name!r}")
            return path.read_bytes()

        try:
            index = LayoutIndex.model_validate_json(read_file("index.json"))
            parts = {}
            for name, digest in index.parts.items():
                data = read_file(name)
                if sha256(data).hexdigest() != digest:
                    raise LmdError(f"Изменена часть разметки Word {name!r}. {_PORTABLE}")
                parts[name] = data
        except LmdError:
            raise
        except (ValueError, OSError) as exc:
            raise LmdError("Не удалось прочитать индекс разметки Word.") from exc
        return cls(index, parts)

    def render(self, project: Project) -> Document:
        from .word_parts import join_parts

        values, digest = _content(project)
        if digest != self.index.structure:
            raise LmdError(f"Изменились структура, разметка или изображения проекта. {_PORTABLE}")
        document = join_parts(self.parts, self.index.media, project.images)
        if any(n.text for n in document.element.body.iter(qn("w:t"))):
            raise LmdError("Обнаружен текст в пустой разметке Word.")
        paragraphs = list(document.element.body.iter(qn("w:p")))
        used = set()
        previous = -1
        for b in self.index.bindings:
            if b.paragraph <= previous or b.paragraph >= len(paragraphs) or b.slot >= len(values):
                raise LmdError("Повреждена карта абзацев Word.")
            previous = b.paragraph
            value = values[b.slot]
            if b.lines:
                slots = [slot for slot in b.lines if slot is not None]
                if not slots or slots[0] != b.slot or max(slots) >= len(values):
                    raise LmdError("Повреждена карта строк таблицы Word.")
                separator = BLOCK_BREAK if b.runs.startswith("3,") else "\n"
                value = separator.join(values[slot] if slot is not None else "" for slot in b.lines)
                used.update(slots)
            if not fill_paragraph(paragraphs[b.paragraph], b.runs, value):
                raise LmdError(f"Нельзя сохранить разметку абзаца Word {b.paragraph+1}. {_PORTABLE}")
            used.add(b.slot)
        if len(used) != len(values):
            raise LmdError("Карта Word не охватывает все текстовые блоки.")
        if self.index.version == 2:
            originals = list(document.element.body.iter(qn("m:oMath")))
            sources = project.equations.order
            if len(originals) != len(sources) or len(originals) != len(self.index.equations):
                raise LmdError(f"Изменилось количество формул Word. {_PORTABLE}")
            for original, source, digest in zip(originals, sources, self.index.equations, strict=True):
                # Keep native formatting (including Word-specific options) unless edited.
                if _equation_hash(source) != digest:
                    original.getparent().replace(original, project.equations.copy(source))
        return document
