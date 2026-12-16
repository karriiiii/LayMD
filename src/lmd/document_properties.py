"""Portable Word formatting, limited to properties and their referenced definitions."""

import re
from collections import deque

from docx.document import Document as WordDocument
from docx.opc.constants import CONTENT_TYPE as CT
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.part import Part
from docx.oxml import OxmlElement
from docx.oxml.ns import nsmap, qn
from docx.parts.numbering import NumberingPart
from lxml import etree

from . import table_properties
from .errors import LmdError

_W = qn("w:")
_M = qn("m:")
_W15 = "http://schemas.microsoft.com/office/word/2012/wordml"
_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
_RESTART = "restartNumberingAfterBreak"
_VAL = _W + "val"
_INVALID = "Некорректные свойства оформления документа Word"
_TABLE = {"tblPr", "trPr", "tcPr"}
_MATH = set("mathFont brkBin brkBinSub smallFrac dispDef lMargin rMargin defJc wrapIndent wrapRight "
            "intLim naryLim preSp postSp interSp intraSp".split())
_COMPAT = set("""useSingleBorderforContiguousCells wpJustification noTabHang noLeading
    spaceForUL ulTrailSpace noColumnBalance balanceSingleByteDoubleByteWidth noExtraLineSpacing
    doNotLeaveBackslashAlone noSpaceRaiseLower suppressSpBfAfterPgBrk suppressTopSpacing
    suppressSpacingAtTopOfPage suppressTopSpacingWP swapBordersFacingPages
    convMailMergeEscSeq truncateFontHeightsLikeWP6 mwSmallCaps usePrinterMetrics
    doNotSuppressParagraphBorders wrapTrailSpaces footnoteLayoutLikeWW8 shapeLayoutLikeWW8
    alignTablesRowByRow forgetLastTabAlignment adjustLineHeightInTable autoSpaceLikeWord95
    doNotUseHTMLParagraphAutoSpacing doNotUseWord97LineBreakRules
    layoutRawTableWidth layoutTableRowsApart useWord97LineBreakRules doNotBreakWrappedTables
    doNotSnapToGridInCell selectFldWithFirstOrLastChar applyBreakingRules useWord2002TableStyleRules
    doNotGrowAutofit useFELayout useNormalStyleForList doNotUseIndentAsNumberingTabStop
    useAltKinsokuLineBreakRules allowSpaceOfSameStyleInTable doNotSuppressIndentation
    doNotAutofitConstrainedTables autofitToFirstFixedWidthCell underlineTabInNumList
    displayHangulFixedWidth splitPgBreakAndParaMark doNotVertAlignCellWithSp doNotBreakConstrainedForcedTable
    doNotVertAlignInTxbx useAnsiKerningPairs cachedColBalance""".split())
_TOGGLES = _COMPAT | set("""keepNext keepLines pageBreakBefore widowControl suppressLineNumbers
    suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi
    adjustRightInd snapToGrid contextualSpacing mirrorIndents suppressOverlap b bCs i iCs caps
    smallCaps strike dstrike outline shadow emboss imprint noProof vanish webHidden rtl cs specVanish
    oMath hidden semiHidden unhideWhenUsed qFormat locked autoRedefine isLgl smallFrac dispDef wrapRight
    autoHyphenation doNotHyphenateCaps mirrorMargins gutterAtTop noPunctuationKerning notTrueType""".split())

# Only the named properties under each parent can be encoded. In particular, no
# runs, text, revisions, fields, section breaks or package relationships occur here.
_CHILDREN = {
    "styles": {"style", "docDefaults"},
    "docDefaults": {"pPrDefault", "rPrDefault"},
    "pPrDefault": {"pPr"},
    "rPrDefault": {"rPr"},
    "style": _TABLE | set("name aliases basedOn next link autoRedefine hidden uiPriority semiHidden "
                          "unhideWhenUsed qFormat locked pPr rPr tblStylePr".split()),
    "tblStylePr": _TABLE | {"pPr", "rPr"},
    "pPr": set("""pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers
        pBdr shd tabs suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE autoSpaceDN
        bidi adjustRightInd snapToGrid spacing ind contextualSpacing mirrorIndents suppressOverlap jc
        textDirection textAlignment textboxTightWrap outlineLvl rPr""".split()),
    "numPr": {"ilvl", "numId"},
    "pBdr": {"top", "left", "bottom", "right", "between", "bar"},
    "tabs": {"tab"},
    "rPr": set("""rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint noProof
        snapToGrid vanish webHidden color spacing w kern position sz szCs highlight u effect bdr shd fitText
        vertAlign rtl cs em lang eastAsianLayout specVanish oMath""".split()),
    "numbering": {"abstractNum", "num"},
    "abstractNum": {"nsid", "multiLevelType", "tmpl", "name", "styleLink", "numStyleLink", "lvl"},
    "num": {"abstractNumId", "lvlOverride"},
    "lvlOverride": {"startOverride", "lvl"},
    "lvl": {"start", "numFmt", "lvlRestart", "pStyle", "isLgl", "suff", "lvlText", "lvlJc", "pPr", "rPr"},
    "settings": set("""defaultTabStop autoHyphenation consecutiveHyphenLimit hyphenationZone doNotHyphenateCaps
        mirrorMargins gutterAtTop drawingGridHorizontalSpacing drawingGridVerticalSpacing
        displayHorizontalDrawingGridEvery displayVerticalDrawingGridEvery drawingGridHorizontalOrigin
        drawingGridVerticalOrigin noPunctuationKerning characterSpacingControl compat mathPr themeFontLang
        clrSchemeMapping decimalSymbol listSeparator""".split()),
    "compat": _COMPAT | {"compatSetting"},
    "mathPr": _MATH,
    "font_table": {"font"},
    "font": {"altName", "panose1", "charset", "family", "notTrueType", "pitch", "sig"},
}
_COLOR = {"themeColor", "themeTint", "themeShade"}
_BORDER = _COLOR | {"val", "color", "sz", "space", "shadow", "frame"}
_ATTRS = {
    "style": {"type", "styleId", "customStyle", "default"},
    "tblStylePr": {"type"},
    "framePr": set("dropCap lines w h vSpace hSpace wrap hAnchor vAnchor x xAlign y yAlign hRule anchorLock".split()),
    "ind": set("start startChars end endChars left leftChars right rightChars hanging hangingChars "
               "firstLine firstLineChars".split()),
    "tab": {"val", "leader", "pos"},
    "rFonts": set("ascii hAnsi cs eastAsia asciiTheme hAnsiTheme cstheme eastAsiaTheme hint".split()),
    "lang": {"val", "eastAsia", "bidi"},
    "eastAsianLayout": {"id", "combine", "combineBrackets", "vert", "vertCompress"},
    "fitText": {"val", "id"},
    "color": _COLOR | {"val"},
    "u": _COLOR | {"val", "color"},
    "bdr": _BORDER,
    "shd": _COLOR | {"val", "color", "fill", "themeFill", "themeFillTint", "themeFillShade"},
    "abstractNum": {"abstractNumId", _RESTART},
    "num": {"numId"},
    "lvl": {"ilvl", "tplc", "tentative"},
    "lvlOverride": {"ilvl"},
    "lvlText": {"val", "null"},
    "numFmt": {"val", "format"},
    "compatSetting": {"name", "uri", "val"},
    "themeFontLang": {"val", "eastAsia", "bidi"},
    "font": {"name"},
    "charset": {"val", "characterSet"},
    "sig": {"usb0", "usb1", "usb2", "usb3", "csb0", "csb1"},
    "clrSchemeMapping": set("accent1 accent2 accent3 accent4 accent5 accent6 bg1 bg2 t1 t2 hyperlink "
                            "followedHyperlink".split()),
}
_SPACING = set("line lineRule before after beforeLines afterLines beforeAutospacing afterAutospacing".split())
_NUMBER = set("numId abstractNumId uiPriority ilvl outlineLvl start startOverride lvlRestart kern sz szCs w "
              "spacing position defaultTabStop lMargin rMargin wrapIndent preSp postSp interSp intraSp".split())
_ON = {"1", "true", "on"}
_OFF = {"0", "false", "off"}
_BOOLEAN = _ON | _OFF
_REPEAT = {"tab", "style", "tblStylePr", "abstractNum", "num", "lvl", "lvlOverride", "compatSetting", "font"}
_WORD_URI = "http://schemas.microsoft.com/office/word"


def _attributes(parent: str, tag: str) -> set[str]:
    if parent == "pBdr":
        return _BORDER
    if parent == "pPr" and tag == "spacing":
        return _SPACING
    return _ATTRS.get(tag, set() if tag in _CHILDREN or tag in _TABLE else {"val"})


def _attr_name(tag: str, key: str) -> str:
    if key == _RESTART:
        return f"{{{_W15}}}{key}"
    return (_M if tag in _MATH else _W) + key


def _encode(node, parent: str, keep=None) -> list:
    result = []
    for child in node:
        if not isinstance(child.tag, str) or (keep is not None and child not in keep):
            continue
        tag = etree.QName(child).localname
        if tag not in _CHILDREN[parent] or child.tag != (_M if tag in _MATH or tag == "mathPr" else _W) + tag:
            continue
        allowed = _attributes(parent, tag)
        attrs = {}
        for name, value in child.attrib.items():
            key = name.rsplit("}", 1)[-1]
            if key in allowed and name == _attr_name(tag, key):
                attrs[key] = value
        item = [tag, attrs]
        if tag in _TABLE:
            item.append(table_properties._encode(child, tag))
        elif tag in _CHILDREN:
            item.append(_encode(child, tag))
        result.append(item)
    return result


def _scalar(value) -> bool:
    return isinstance(value, str) and len(value) <= 1024 and not re.search(r"[\x00-\x1f\ud800-\udfff\ufffe\uffff]", value)


def _validate_attrs(parent: str, tag: str, attrs: dict) -> None:
    allowed = _attributes(parent, tag)
    if not isinstance(attrs, dict) or not attrs.keys() <= allowed or not all(map(_scalar, attrs.values())):
        raise LmdError(_INVALID)
    if tag == "style" and (
        not attrs.get("styleId") or attrs.get("type") not in {"paragraph", "character", "table", "numbering"}
    ):
        raise LmdError(_INVALID)
    if tag == "compatSetting" and (attrs.get("uri") != _WORD_URI or not attrs.get("name") or "val" not in attrs):
        raise LmdError(_INVALID)
    if tag == "font" and not attrs.get("name", "").strip():
        raise LmdError(_INVALID)
    if tag == "altName" and not attrs.get("val", "").strip():
        raise LmdError(_INVALID)
    if tag == "panose1" and not re.fullmatch("[0-9A-Fa-f]{20}", attrs.get("val", "")):
        raise LmdError(_INVALID)
    if tag == "charset" and not re.fullmatch("[0-9A-Fa-f]{2}", attrs.get("val", "")):
        raise LmdError(_INVALID)
    if tag == "family" and attrs.get("val") not in {"auto", "decorative", "modern", "roman", "script", "swiss"}:
        raise LmdError(_INVALID)
    if tag == "pitch" and attrs.get("val") not in {"default", "fixed", "variable"}:
        raise LmdError(_INVALID)
    if tag == "sig" and (attrs.keys() != allowed or not all(re.fullmatch("[0-9A-Fa-f]{8}", value)
                                                           for value in attrs.values())):
        raise LmdError(_INVALID)
    for key in ("default", "customStyle", _RESTART, "tentative", "null", "beforeAutospacing", "afterAutospacing"):
        if key in attrs and attrs[key] not in _BOOLEAN:
            raise LmdError(_INVALID)
    if tag in _TOGGLES and attrs.get("val", "1") not in _BOOLEAN:
        raise LmdError(_INVALID)
    if allowed == {"val"} and tag not in _TOGGLES and "val" not in attrs:
        raise LmdError(_INVALID)
    if tag == "tab" and not {"val", "pos"} <= attrs.keys():
        raise LmdError(_INVALID)
    if tag == "tblStylePr" and not attrs.get("type"):
        raise LmdError(_INVALID)
    if tag in ("abstractNum", "num"):
        value = attrs.get(tag + "Id", "")
        if not re.fullmatch(r"[0-9]{1,10}", value) or (tag == "num" and int(value) == 0):
            raise LmdError(_INVALID)
    if tag in ("lvl", "lvlOverride") and not re.fullmatch(r"[0-8]", attrs.get("ilvl", "")):
        raise LmdError(_INVALID)
    if tag in _NUMBER and "val" in allowed and not re.fullmatch(r"-?[0-9]{1,10}", attrs.get("val", "")):
        raise LmdError(_INVALID)
    if tag in ("numId", "abstractNumId", "defaultTabStop", "sz", "szCs") and int(attrs["val"]) < 0:
        raise LmdError(_INVALID)
    if tag == "ilvl" and not 0 <= int(attrs["val"]) <= 8:
        raise LmdError(_INVALID)
    if tag in ("pStyle", "rStyle", "basedOn", "link", "next", "styleLink", "numStyleLink") and not attrs.get("val"):
        raise LmdError(_INVALID)
    if tag in ("ind", "spacing", "tab"):
        for key, value in attrs.items():
            if key in {"val", "lineRule", "leader", "beforeAutospacing", "afterAutospacing"}:
                continue
            if not re.fullmatch(r"-?[0-9]{1,10}(?:\.[0-9]+)?(?:mm|cm|in|pt|pc|pi)?", value):
                raise LmdError(_INVALID)


def _decode(parent: str, data: list):
    if not isinstance(data, list):
        raise LmdError(_INVALID)
    nodes = []
    seen = set()
    for item in data:
        if not isinstance(item, list) or len(item) not in (2, 3):
            raise LmdError(_INVALID)
        tag, attrs = item[:2]
        if (not isinstance(tag, str) or tag not in _CHILDREN[parent]
                or (len(item) == 3) != (tag in _CHILDREN or tag in _TABLE)):
            raise LmdError(_INVALID)
        _validate_attrs(parent, tag, attrs)
        if tag not in _REPEAT and tag in seen:
            raise LmdError(_INVALID)
        seen.add(tag)
        if tag in _TABLE:
            node = table_properties._decode(tag, item[2])
        else:
            prefix = "m" if tag == "mathPr" or tag in _MATH else "w"
            declarations = {"w": nsmap["w"], "w15": _W15, "mc": _MC} if _RESTART in attrs else None
            node = OxmlElement(prefix + ":" + tag, nsdecls=declarations)
            if _RESTART in attrs:
                node.set(f"{{{_MC}}}Ignorable", "w15")
            if tag in _CHILDREN:
                node.extend(_decode(tag, item[2]))
        for key, value in attrs.items():
            node.set(_attr_name(tag, key), value)
        nodes.append(node)
    return nodes


def encode_properties(element) -> list:
    """Capture paragraph or character formatting independently of section properties."""
    if element is None:
        return []
    if element.tag not in (_W + "pPr", _W + "rPr"):
        raise LmdError(_INVALID)
    return _encode(element, etree.QName(element).localname)


def decode_properties(tag: str, data: list):
    """Validate formatted children and return a fresh pPr or rPr element."""
    if tag not in ("pPr", "rPr"):
        raise LmdError(_INVALID)
    node = OxmlElement("w:" + tag)
    node.extend(_decode(tag, data))
    return node


def _stories(document: WordDocument):
    yield document.element
    for rel in document.part.rels.values():
        if rel.reltype in (RT.HEADER, RT.FOOTER) and not rel.is_external:
            yield rel.target_part.element


def _part(document: WordDocument, reltype: str):
    try:
        return document.part.part_related_by(reltype)
    except KeyError:
        return None


_IDS = {"style": "styleId", "num": "numId", "abstractNum": "abstractNumId"}
_REFS = {**{_W + tag: "style" for tag in (
    "pStyle", "rStyle", "tblStyle", "basedOn", "link", "next", "styleLink", "numStyleLink"
)}, _W + "numId": "num", _W + "abstractNumId": "abstractNum"}


def _definitions(document: WordDocument, styles, numbering):
    """Follow dependencies from body, headers, footers and default styles until closed."""
    definitions = {}
    queue = deque(_stories(document))
    for root in (styles, numbering):
        if root is None:
            continue
        for node in root:
            if node.tag == _W + "docDefaults" or node.get(_W + "default") in _ON:
                queue.append(node)
            if node.tag in (_W + "style", _W + "num", _W + "abstractNum"):
                kind = etree.QName(node).localname
                definitions[kind, node.get(_W + _IDS[kind])] = node
    seen = set()
    while queue:
        current = queue.popleft()
        if current in seen:
            continue
        seen.add(current)
        for ref in current.iter(*_REFS):
            target = definitions.get((_REFS[ref.tag], ref.get(_VAL)))
            if target is not None:
                queue.append(target)
    return seen


def _font_scheme(document: WordDocument):
    part = _part(document, RT.THEME)
    if part is None:
        return None, None
    parser = etree.XMLParser(resolve_entities=False, no_network=True)
    root = etree.fromstring(part.blob, parser)
    return part, root.find(".//a:fontScheme", nsmap)


_FAMILIES = ("majorFont", "minorFont")
_SCRIPTS = ("latin", "ea", "cs")


def _capture_fonts(document: WordDocument) -> dict:
    _, scheme = _font_scheme(document)
    fonts = {}
    if scheme is None:
        return fonts
    for name in _FAMILIES:
        group = scheme.find(qn("a:" + name))
        if group is None:
            continue
        fonts[name] = {}
        for key in _SCRIPTS:
            node = group.find(qn("a:" + key))
            if node is not None:
                fonts[name][key] = node.get("typeface", "")
        for node in group.findall(qn("a:font")):
            if re.fullmatch(r"[A-Z][a-z]{3}", node.get("script", "")):
                fonts[name][node.get("script")] = node.get("typeface", "")
    return fonts


def capture_document(original: WordDocument) -> dict:
    """Select only the definitions that affect layout and omit unused template styles."""
    # document.styles and .settings would create missing parts on the original.
    styles, numbering, settings = (getattr(_part(original, kind), "element", None)
                                   for kind in (RT.STYLES, RT.NUMBERING, RT.SETTINGS))
    keep = _definitions(original, styles, numbering)
    properties = {
        "styles": _encode(styles, "styles", keep) if styles is not None else [],
        "numbering": _encode(numbering, "numbering", keep) if numbering is not None else [],
        "settings": _encode(settings, "settings") if settings is not None else [],
        "theme_fonts": _capture_fonts(original),
    }
    # Theme names and the character sets, aliases and metrics in the Word font
    # table are independent. Never follow references to embedded font binaries.
    part = _part(original, RT.FONT_TABLE)
    if part is not None:
        parser = etree.XMLParser(resolve_entities=False, no_network=True)
        properties["font_table"] = _encode(etree.fromstring(part.blob, parser), "font_table")
    validate_document(properties)
    return properties


def _read(properties: dict):
    mandatory = {"styles", "numbering", "settings", "theme_fonts"}
    if not isinstance(properties, dict) or set(properties) - {"font_table"} != mandatory:
        raise LmdError(_INVALID)
    fonts = properties["theme_fonts"]
    if not isinstance(fonts, dict) or not fonts.keys() <= set(_FAMILIES):
        raise LmdError(_INVALID)
    for group in fonts.values():
        if not isinstance(group, dict):
            raise LmdError(_INVALID)
        for key, value in group.items():
            if (not isinstance(key, str) or not _scalar(value) or
                    (key not in _SCRIPTS and not re.fullmatch(r"[A-Z][a-z]{3}", key))):
                raise LmdError(_INVALID)
    styles = _decode("styles", properties["styles"])
    numbering = _decode("numbering", properties["numbering"])
    settings = _decode("settings", properties["settings"])
    font_table = None
    if "font_table" in properties:
        font_table = _decode("font_table", properties["font_table"])
        if len({node.get(_W + "name") for node in font_table}) != len(font_table):
            raise LmdError(_INVALID)
    defaults = set()
    ids = {tag: set() for tag in _IDS}
    for node in styles + numbering:
        tag = etree.QName(node).localname
        if tag not in _IDS:
            continue
        key = node.get(_W + _IDS[tag])
        if key in ids[tag]:
            raise LmdError(_INVALID)
        ids[tag].add(key)
        if node.get(_W + "default") in _ON:
            kind = node.get(_W + "type")
            if kind in defaults:
                raise LmdError(_INVALID)
            defaults.add(kind)
        levels = [child.get(_W + "ilvl") for child in node if child.tag in (_W + "lvl", _W + "lvlOverride")]
        if len(levels) != len(set(levels)):
            raise LmdError(_INVALID)
    for node in numbering:
        if node.tag == _W + "num":
            abstract = node.find(_W + "abstractNumId")
            if abstract is None or abstract.get(_VAL) not in ids["abstractNum"]:
                raise LmdError(_INVALID)
    return styles, numbering, settings, ids, defaults, font_table


def validate_document(properties: dict) -> None:
    """Reject malformed property data before rendering the first cell."""
    if properties != {}:
        _read(properties)


def _rename_generated(document: WordDocument, numbering, ids: dict) -> None:
    # Source references are restored later, so only references in the generated
    # document may be rewritten here. List IDs and abstract IDs are independent.
    replacements = {kind: {} for kind in _IDS}
    styles = document.styles.element
    for kind, attr in _IDS.items():
        root = styles if kind == "style" else numbering
        if root is None:
            continue
        existing = {node.get(_W + attr): node for node in root.findall(_W + kind)}
        taken = ids[kind] | existing.keys()
        index = 0 if kind == "style" else max(map(int, taken), default=0) + 1
        for key, node in existing.items():
            if key not in ids[kind] or (kind == "style" and not key.startswith("LmdStyle")):
                continue
            prefix = "LmdStyle" if kind == "style" else ""
            while prefix + str(index) in taken:
                index += 1
            replacements[kind][key] = prefix + str(index)
            node.set(_W + attr, replacements[kind][key])
            index += 1
    if any(replacements.values()):
        for root in (*_stories(document), styles, numbering):
            if root is not None:
                for ref in root.iter(*_REFS):
                    new = replacements[_REFS[ref.tag]].get(ref.get(_VAL))
                    if new is not None:
                        ref.set(_VAL, new)


def _apply_styles(root, styles, source_ids, defaults):
    names = {name.get(_VAL) for style in styles for name in style.findall(_W + "name")}
    taken = names | {name.get(_VAL) for name in root.iter(_W + "name")}
    for node in root.findall(_W + "style"):
        if node.get(_W + "styleId") in source_ids:
            root.remove(node)
            continue
        if node.get(_W + "type") in defaults:
            node.attrib.pop(_W + "default", None)
        name = node.find(_W + "name")
        if name is not None and name.get(_VAL) in names:
            base = name.get(_VAL)
            index = 1
            while f"{base} (LMD {index})" in taken:
                index += 1
            name.set(_VAL, f"{base} (LMD {index})")
            taken.add(name.get(_VAL))
    for node in styles:
        if node.tag == _W + "docDefaults":
            old = root.find(node.tag)
            if old is not None:
                root.remove(old)
            root.insert(0, node)
        else:
            root.append(node)


# Preserve the ordering of settings relative to python-docx's template and
# section-level options, even for properties the template does not provide.
_ORDER = """zoom mirrorMargins gutterAtTop proofState defaultTabStop autoHyphenation consecutiveHyphenLimit
    hyphenationZone doNotHyphenateCaps evenAndOddHeaders drawingGridHorizontalSpacing drawingGridVerticalSpacing
    displayHorizontalDrawingGridEvery displayVerticalDrawingGridEvery drawingGridHorizontalOrigin
    drawingGridVerticalOrigin noPunctuationKerning characterSpacingControl savePreviewPicture compat rsids
    mathPr themeFontLang clrSchemeMapping doNotAutoCompressPictures shapeDefaults decimalSymbol listSeparator""".split()


def _apply_settings(root, settings):
    managed = {_W + key for key in _CHILDREN["settings"]} | {_M + "mathPr"}
    for item in list(root):
        if item.tag in managed:
            root.remove(item)
    for node in settings:
        position = _ORDER.index(etree.QName(node).localname)
        for i, other in enumerate(root):
            if etree.QName(other).localname in _ORDER[position + 1:]:
                root.insert(i, node)
                break
        else:
            root.append(node)


def _apply_fonts(document: WordDocument, fonts: dict) -> None:
    if not fonts:
        return
    part, scheme = _font_scheme(document)
    if scheme is None:
        return
    for name, mapping in fonts.items():
        group = scheme.find(qn("a:" + name))
        if group is None:
            continue
        for child in group.findall(qn("a:font")):
            group.remove(child)
        for key, value in mapping.items():
            if key in _SCRIPTS:
                child = group.find(qn("a:" + key))
                if child is not None:
                    child.set("typeface", value)
            else:
                etree.SubElement(group, qn("a:font"), script=key, typeface=value)
    part._blob = etree.tostring(scheme.getroottree(), encoding="UTF-8", xml_declaration=True, standalone=True)


def _apply_font_table(document: WordDocument, declarations: list) -> None:
    root = OxmlElement("w:fonts")
    root.extend(declarations)
    blob = etree.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)
    part = _part(document, RT.FONT_TABLE)
    if part is None:
        package = document.part.package
        name = package.next_partname("/word/fontTable%d.xml")
        part = Part(name, CT.WML_FONT_TABLE, blob, package)
        document.part.relate_to(part, RT.FONT_TABLE)
    else:
        part._blob = blob


def apply_document(generated: WordDocument, properties: dict) -> None:
    """Install native Word IDs before applying the imported paragraph and table properties."""
    if properties == {}:
        return
    styles, definitions, settings, ids, defaults, font_table = _read(properties)
    part = _part(generated, RT.NUMBERING)
    numbering = part.element if part is not None else None
    if definitions and numbering is None:
        # python-docx 1.2 leaves NumberingPart.new() unimplemented.
        package = generated.part.package
        name = package.next_partname("/word/numbering%d.xml")
        numbering = OxmlElement("w:numbering")
        generated.part.relate_to(NumberingPart(name, CT.WML_NUMBERING, numbering, package), RT.NUMBERING)
    _rename_generated(generated, numbering, ids)
    _apply_styles(generated.styles.element, styles, ids["style"], defaults)
    for node in definitions:
        if node.tag == _W + "abstractNum":
            numbering.insert_element_before(node, "w:num", "w:numIdMacAtCleanup")
        else:
            numbering.insert_element_before(node, "w:numIdMacAtCleanup")
    _apply_settings(generated.settings.element, settings)
    _apply_fonts(generated, properties["theme_fonts"])
    if font_table is not None:
        _apply_font_table(generated, font_table)
