"""Keep Word numbering shared between headings, even across section boundaries."""

from typing import get_args

from docx.document import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml.ns import nsmap

from ..models.layout import NumberFormat, NumberingLevel
from .paragraphs import _val


class Numbering:
    def __init__(self, document: Document, warnings: list[str]):
        self.warnings = warnings
        self.definitions: dict[str, list[dict]] = {}
        self.counters: dict[tuple[str, int], int] = {}
        try:
            self.root = document.part.part_related_by(RT.NUMBERING).element
        except KeyError:
            self.root = None

    def _read_level(self, num, abstract, depth: int) -> dict:
        override = num.find(f'w:lvlOverride[@w:ilvl="{depth}"]', nsmap) if num is not None else None
        level = abstract.find(f'w:lvl[@w:ilvl="{depth}"]', nsmap) if abstract is not None else None

        def value(field: str) -> str | None:
            return _val(override, f"w:lvl/w:{field}") or _val(level, f"w:{field}")

        fmt = value("numFmt") or "decimal"
        if fmt not in (*get_args(NumberFormat), "bullet"):
            self.warnings.append(f"Формат списка {fmt} заменён на decimal.")
            fmt = "decimal"
        template = value("lvlText") or f"%{depth + 1}."
        if fmt == "bullet" and any("\ue000" <= c <= "\uf8ff" for c in template):
            template = "•"
        start = _val(override, "w:startOverride") or value("start") or "1"
        suffix = value("suff") or "tab"
        rule = NumberingLevel(
            format=fmt, template=template[:255], start=int(start) if start.isdecimal() else 1,
            suffix=suffix if suffix in ("space", "nothing") else "tab",
        )
        return rule.model_dump(exclude_defaults=True)

    def reference(self, info: tuple[bool, int, int, str], named: bool) -> dict | None:
        ordered, depth, start, key = info
        name = key.replace(":", "_")
        # Unrelated simple lists remain ordinary Markdown. A heading list can also
        # contain regular paragraphs that increment the same Word counter.
        if not named and name not in self.definitions:
            return None
        levels = self.definitions.setdefault(name, [])
        if len(levels) <= depth:
            num = abstract = None
            if self.root is not None and key.startswith("num:"):
                num = self.root.find(f'w:num[@w:numId="{key[4:]}"]', nsmap)
                aid = _val(num, "w:abstractNumId")
                if aid and aid.isdecimal():
                    abstract = self.root.find(f'w:abstractNum[@w:abstractNumId="{aid}"]', nsmap)
            for index in range(len(levels), depth + 1):
                levels.append(self._read_level(num, abstract, index))
            if abstract is None:
                levels[depth] = {"format": "decimal" if ordered else "bullet", "start": start,
                                 "template": f"%{depth + 1}." if ordered else "•"}
        return {"id": name, "level": depth + 1}
