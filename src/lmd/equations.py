"""Transport Office Math across Markdown, table cells and saved Word layouts."""

import re
from copy import deepcopy
from dataclasses import dataclass, field
from hashlib import sha256
from pathlib import Path

from docx.oxml.ns import nsmap, qn
from lxml import etree

from .errors import LmdError
from .math_latex import to_omml
from .math_omml import to_latex

MATH_TYPES = {"math_inline", "math_block"}
_REFERENCE = re.compile(r"\\omml\{([a-f0-9]{64})\}")
# A native equation may carry Word font properties. Do not accept arbitrary
# document content, relationships, fields or embedded objects in an equation.
_RUN_PROPERTIES = set("""rPr rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline
    shadow emboss imprint noProof snapToGrid vanish webHidden color spacing w kern position
    sz szCs highlight u effect bdr shd fitText vertAlign rtl cs em lang eastAsianLayout
    specVanish oMath""".split())


def _check_native(root: etree._Element) -> None:
    if root.tag != qn("m:oMath"):
        raise LmdError("Ожидалась формула m:oMath")
    for node in root.iter():
        if not isinstance(node.tag, str):
            raise LmdError("Недопустимая разметка в формуле Word")
        name = etree.QName(node)
        if name.namespace == nsmap["w"] and name.localname in _RUN_PROPERTIES:
            if node.tag != qn("w:rPr") and node.getparent().tag != qn("w:rPr"):
                raise LmdError("Некорректное свойство текста в формуле Word")
        elif name.namespace != nsmap["m"] or (node is not root and name.localname in ("oMath", "oMathPara")):
            raise LmdError(f"Недопустимый элемент формулы Word {name.localname}")
        for key in node.attrib:
            if key != qn("xml:space") and etree.QName(key).namespace not in (nsmap["m"], nsmap["w"]):
                raise LmdError("Недопустимый атрибут формулы Word")


def _native_bytes(element: etree._Element) -> bytes:
    node = deepcopy(element)
    _check_native(node)
    etree.cleanup_namespaces(node)
    return etree.tostring(node, encoding="utf-8", with_tail=False)


def inline_display(paragraph: etree._Element) -> bool:
    """A Word display can share its paragraph with a label or equation number."""
    return bool(paragraph.xpath(
        "./m:oMathPara and (./w:r/w:t or ./w:r/w:tab or ./w:hyperlink or ./m:oMath)"
    ))


def equation_source(element: etree._Element, root: Path | None = None,
                    warnings: list[str] | None = None) -> str:
    """Prefer editable markup, retaining unsupported equations in a local XML file."""
    try:
        latex = to_latex(element).strip()
        if any(char in latex for char in "\r\n\x60"):
            raise LmdError("Недопустимый разделитель формулы")
        to_omml(latex)
        return latex
    except LmdError:
        data = _native_bytes(element)
        digest = sha256(data).hexdigest()
        if root is not None:
            folder = root / "cells" / "omml"
            folder.mkdir(exist_ok=True)
            (folder / f"{digest}.xml").write_bytes(data)
        if warnings is not None:
            message = "Сложная формула сохранена в cells/omml в исходном формате Word."
            if message not in warnings:
                warnings.append(message)
        return rf"\omml{{{digest}}}"


def _load_native(root: Path, digest: str) -> etree._Element:
    path = (root / "cells" / "omml" / f"{digest}.xml").resolve()
    if not path.is_relative_to(root / "cells" / "omml") or not path.is_file():
        raise LmdError(f"Нет исходной формулы cells/omml/{digest}.xml")
    data = path.read_bytes()
    if sha256(data).hexdigest() != digest:
        raise LmdError(f"Изменена исходная формула {path.name}")
    try:
        node = etree.fromstring(data, etree.XMLParser(resolve_entities=False, no_network=True))
    except etree.XMLSyntaxError as exc:
        raise LmdError("Ошибка XML формулы Word") from exc
    if node.getroottree().docinfo.doctype:
        raise LmdError("DTD в формулах Word не поддерживается")
    _check_native(node)
    return node


@dataclass
class Equations:
    """Validated expression trees, with occurrence order for exact Word imports."""

    order: list[str] = field(default_factory=list)
    _nodes: dict[str, etree._Element] = field(default_factory=dict)

    def register(self, root: Path, source: str) -> None:
        if source not in self._nodes:
            ref = _REFERENCE.fullmatch(source)
            self._nodes[source] = _load_native(root, ref[1]) if ref else to_omml(source)
        self.order.append(source)

    def copy(self, source: str) -> etree._Element:
        return deepcopy(self._nodes[source])
