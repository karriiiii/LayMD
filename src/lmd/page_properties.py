"""Portable page geometry and self-contained, local header/footer content."""

from __future__ import annotations

import json
import re
from collections import defaultdict, deque
from copy import deepcopy
from hashlib import sha256
from typing import TYPE_CHECKING, Literal

from docx.document import Document as WordDocument
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsmap, qn
from lxml import etree
from pydantic import Field, ValidationError

from .errors import LmdError
from .models.layout import Schema

if TYPE_CHECKING:
    from .loader.resolver import Project


# Section properties have no text. Header/footer parts are stored separately and
# referenced by local indices, never by package paths or source relationship IDs.
_SECTION = {
    "sectPr": "footnotePr endnotePr type pgSz pgMar paperSrc pgBorders lnNumType pgNumType "
              "cols formProt vAlign noEndnote titlePg textDirection bidi rtlGutter docGrid".split(),
    "cols": ["col"],
    "pgBorders": ["top", "left", "bottom", "right"],
    "footnotePr": ["pos", "numFmt", "numStart", "numRestart"],
    "endnotePr": ["pos", "numFmt", "numStart", "numRestart"],
}
_SECTION_ATTRS = set((
    "rsidR rsidRPr rsidDel rsidSect val w h orient code top right bottom left header footer gutter "
    "first other zOrder display offsetFrom sz space color themeColor themeTint themeShade shadow frame "
    "countBy start distance restart fmt chapStyle chapSep equalWidth num sep type linePitch charSpace"
).split())
_STORY_TYPES = {"header": RT.HEADER, "footer": RT.FOOTER}
_STORY_ROOTS = {"header": qn("w:hdr"), "footer": qn("w:ftr")}
_VARIANTS = ("default", "even", "first")
_SLOTS = [f"{kind}/{variant}" for kind in _STORY_TYPES for variant in _VARIANTS]
_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
_VML = "urn:schemas-microsoft-com:vml"
_OFFICE = "urn:schemas-microsoft-com:office:office"
_SHAPE = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
_WP14 = "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing"
_STORY_ELEMENTS = {
    nsmap["w"]: """hdr ftr p pPr pStyle r rPr rStyle t tabs tab br cr noBreakHyphen noProof
        jc spacing ind rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint
        vanish webHidden color w kern position sz szCs highlight u bdr shd vertAlign rtl cs lang
        keepNext keepLines pageBreakBefore widowControl snapToGrid contextualSpacing bidi textAlignment
        pBdr top left bottom right between bar framePr fldChar fldSimple instrText pgNum
        drawing pict txbxContent proofErr bookmarkStart bookmarkEnd lastRenderedPageBreak
        tbl tblPr tblStyle tblW tblInd tblBorders insideH insideV tblLayout tblLook tblCellMar
        tblGrid gridCol tr trPr trHeight cantSplit tblHeader tc tcPr tcW tcBorders tcMar vAlign
        gridSpan vMerge noWrap textDirection""".split(),
    _MC: ["AlternateContent", "Choice", "Fallback"],
    nsmap["wp"]: """anchor inline simplePos positionH positionV posOffset align extent effectExtent
        wrapNone wrapSquare wrapTopAndBottom docPr cNvGraphicFramePr""".split(),
    nsmap["a"]: """graphicFrameLocks graphic graphicData spLocks xfrm off ext prstGeom avLst
        noAutofit spAutoFit noFill solidFill srgbClr schemeClr ln prstDash""".split(),
    _SHAPE: "wsp cNvSpPr spPr txbx bodyPr".split(),
    _VML: "shapetype stroke path shape textbox".split(),
    "urn:schemas-microsoft-com:office:word": ["wrap"],
}
_ALLOWED_TAGS = {f"{{{ns}}}{tag}" for ns, tags in _STORY_ELEMENTS.items() for tag in tags}
_ATTR_NS = {None, nsmap["w"], nsmap["w14"], nsmap["xml"], _WP14, _OFFICE, _MC}
_INVALID = "Некорректные свойства разделов или колонтитулов Word"


class _Zone(Schema):
    name: str = Field(min_length=1)
    digest: str = Field(pattern=r"^[0-9a-f]{64}$")
    section: list
    references: dict[str, int]


class _Story(Schema):
    kind: Literal["header", "footer"]
    fragment: str


class _Pages(Schema):
    even_and_odd: bool
    stories: list[_Story]
    zones: list[_Zone]


def _digest(project: Project, name: str) -> str:
    page = project.layout.page_layouts[name].model_dump(mode="json")
    return sha256(json.dumps(page, sort_keys=True).encode()).hexdigest()


def _save_section(node) -> list:
    tag = etree.QName(node).localname
    attrs = {etree.QName(k).localname: v for k, v in node.attrib.items()
             if k.startswith(qn("w:")) and etree.QName(k).localname in _SECTION_ATTRS}
    allowed = {qn("w:" + key) for key in _SECTION.get(tag, ())}
    children = [_save_section(c) for c in node if c.tag in allowed]
    return [tag, attrs, children]


def _section(data: list, parent: str | None = None):
    if not isinstance(data, list) or len(data) != 3:
        raise LmdError(_INVALID)
    tag, attrs, children = data
    allowed = _SECTION.get(parent, ()) if parent else ("sectPr",)
    if tag not in allowed or not isinstance(attrs, dict) or not isinstance(children, list):
        raise LmdError(_INVALID)
    node = OxmlElement("w:" + tag)
    for key, value in attrs.items():
        if key not in _SECTION_ATTRS or not isinstance(value, str) or not re.fullmatch(r"[\w.+%-]{1,100}", value):
            raise LmdError(_INVALID)
        node.set(qn("w:" + key), value)
    node.extend(_section(item, tag) for item in children)
    return node


def _story(story: _Story):
    """Admit only self-contained text, PAGE, tables and text-box drawing markup."""
    data = story.fragment.encode()
    root = etree.fromstring(data, parser=etree.XMLParser(resolve_entities=False, no_network=True))
    if (root.getroottree().docinfo.doctype or root.tag != _STORY_ROOTS[story.kind]
            or root.getprevious() is not None or root.getnext() is not None):
        raise LmdError(_INVALID)
    for node in root.iter():
        if node.tag not in _ALLOWED_TAGS:
            raise LmdError(_INVALID)
        for key, value in node.attrib.items():
            name = etree.QName(key)
            if name.namespace not in _ATTR_NS or name.localname.lower() in {
                "src", "href", "link", "relid", "gfxdata", "action", "macro", "onaction", "base",
            }:
                raise LmdError(_INVALID)
            if name.localname == "style" and not re.fullmatch(r"[\w.%;: +,-]+", value):
                raise LmdError(_INVALID)
            if name.localname == "uri" and value != _SHAPE:
                raise LmdError(_INVALID)
            if key == "type" and node.tag == f"{{{_VML}}}shape" and not value.startswith("#"):
                raise LmdError(_INVALID)
        if node.tag in (qn("w:instrText"), qn("w:fldSimple")):
            text = node.text if node.tag == qn("w:instrText") else node.get(qn("w:instr"))
            if not re.fullmatch(r"\s*PAGE(?:\s+\\\*\s+(?:MERGEFORMAT|Arabic|Roman|Alphabetic))*\s*",
                                text or "", re.I):
                raise LmdError(_INVALID)
    return parse_xml(data)


def _read(properties: dict):
    try:
        pages = _Pages.model_validate(properties)
        stories = [_story(item) for item in pages.stories]
        for zone in pages.zones:
            _section(zone.section)
            for key, i in zone.references.items():
                if key not in _SLOTS or not -1 <= i < len(stories):
                    raise LmdError(_INVALID)
                if i >= 0 and pages.stories[i].kind != key.split("/")[0]:
                    raise LmdError(_INVALID)
        return pages, stories
    except (ValidationError, etree.XMLSyntaxError, UnicodeError) as exc:
        raise LmdError(_INVALID) from exc


def validate_pages(properties: dict) -> None:
    if properties != {}:
        _read(properties)


def capture_pages(
    document: WordDocument, names: list[str], project: Project, warnings: list[str],
) -> dict:
    """Use layout names, with an occurrence index for reused page layouts."""
    if len(names) != len(document.sections):
        warnings.append("Число разделов Word изменилось. Использовано оформление из layout.yaml.")
        return {}
    pages = _Pages(even_and_odd=document.settings.odd_and_even_pages_header_footer, stories=[], zones=[])
    by_rid = {}
    for section, name in zip(document.sections, names, strict=True):
        refs = {}
        for child in section._sectPr:
            if child.tag not in (qn("w:headerReference"), qn("w:footerReference")):
                if child.tag not in {qn("w:" + k) for k in _SECTION["sectPr"]}:
                    warnings.append("Пропущено неподдерживаемое свойство раздела Word.")
                continue
            kind = "header" if child.tag == qn("w:headerReference") else "footer"
            variant = child.get(qn("w:type"), "default")
            key = f"{kind}/{variant}"
            rid = child.get(qn("r:id"))
            if key not in _SLOTS:
                warnings.append("Пропущен неизвестный вариант колонтитула Word.")
                continue
            if rid not in by_rid:
                rel = document.part.rels.get(rid)
                try:
                    if not rel or rel.is_external or rel.reltype != _STORY_TYPES[kind]:
                        raise LmdError(_INVALID)
                    root = deepcopy(rel.target_part.element)
                    for node in root.iter():
                        node.attrib.pop(f"{{{_OFFICE}}}gfxdata", None)
                    item = _Story(kind=kind, fragment=etree.tostring(root, encoding="unicode"))
                    _story(item)
                except (LmdError, etree.XMLSyntaxError):
                    warnings.append("Сложный колонтитул Word заменён настройками страницы из layout.yaml.")
                    by_rid[rid] = -1
                else:
                    by_rid[rid] = len(pages.stories)
                    pages.stories.append(item)
            refs[key] = by_rid[rid]
        pages.zones.append(_Zone(name=name, digest=_digest(project, name),
                                 section=_save_section(section._sectPr), references=refs))
    return pages.model_dump()


def apply_pages(document: WordDocument, names: list[str], project: Project, properties: dict) -> None:
    """Retain inherited stories after moving, editing or deleting their original owner."""
    if properties == {}:
        return
    pages, stories = _read(properties)
    if len(document.sections) != len(names):
        return
    digests = {name: _digest(project, name) for name in set(names) if name in project.layout.page_layouts}
    if not any(digests.get(zone.name) == zone.digest for zone in pages.zones):
        return
    by_name = defaultdict(deque)
    effective = {}
    for zone in pages.zones:
        effective.update(zone.references)
        by_name[zone.name].append((zone, effective.copy()))

    # Plan in two phases. Detach superseded generated parts before assigning local
    # relationships so the package can reuse their Word part names and numbers.
    plans = []
    active = {}
    old_ids = set()
    for section, name in zip(document.sections, names, strict=True):
        zone, desired = by_name[name].popleft() if by_name[name] else (None, {})
        props = section._sectPr
        generated = {}
        for node in list(props):
            if node.tag in (qn("w:headerReference"), qn("w:footerReference")):
                kind = "header" if node.tag == qn("w:headerReference") else "footer"
                key = kind + "/" + node.get(qn("w:type"), "default")
                generated[key] = node.get(qn("r:id"))
                props.remove(node)
        old_ids.update(generated.values())
        if zone is not None and zone.digest == digests.get(name):
            replacement = _section(zone.section)
            props.clear()
            props.attrib.update(replacement.attrib)
            props.extend(list(replacement))
            explicit = zone.references
        else:
            # Newly generated single headers must cover even pages too if another
            # unchanged section uses distinct odd/even stories in this document.
            if pages.even_and_odd:
                for kind in _STORY_TYPES:
                    if kind + "/default" in generated:
                        generated.setdefault(kind + "/even", generated[kind + "/default"])
            explicit = desired = generated
        refs = {}
        for key in dict.fromkeys([*explicit, *_SLOTS]):
            value = desired.get(key)
            if value == -1:
                value = generated.get(key)
            if key in explicit or active.get(key) != value:
                refs[key] = value
            active[key] = value
        plans.append((props, refs))

    retained = {value for _, refs in plans for value in refs.values() if isinstance(value, str)}
    for rid in old_ids - retained:
        if rid in document.part.rels:
            del document.part.rels[rid]
    created = {}
    for props, refs in plans:
        for index, (key, value) in enumerate(refs.items()):
            kind, variant = key.split("/")
            if isinstance(value, str):
                rid = value
            else:
                # An absent story after an unrelated section needs an explicit
                # empty part, otherwise Word would inherit the preceding content.
                if (kind, value) not in created:
                    new = (document.part.add_header_part if kind == "header"
                           else document.part.add_footer_part)
                    part, rid = new()
                    if value is not None:
                        part._element = stories[value]
                    created[kind, value] = rid
                rid = created[kind, value]
            ref = OxmlElement("w:" + kind + "Reference")
            ref.set(qn("w:type"), variant)
            ref.set(qn("r:id"), rid)
            props.insert(index, ref)
    document.settings.odd_and_even_pages_header_footer = pages.even_and_odd
