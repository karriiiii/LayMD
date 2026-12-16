"""Apply text-free Word drawings to one group of editable paragraphs."""

import re
from collections import defaultdict, deque
from copy import deepcopy

from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import parse_xml
from docx.oxml.ns import nsmap, qn
from docx.text.paragraph import Paragraph
from lxml import etree

from .errors import LmdError
from .word_text import fill_paragraph, strip_paragraph

_ERROR = "Некорректные свойства рисунка Word"
_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
_OFFICE = "http://schemas.microsoft.com/office/word/2010/"
_VML = "urn:schemas-microsoft-com:vml"
_NS = {
    **nsmap, "mc": _MC, "v": _VML,
    "o": "urn:schemas-microsoft-com:office:office",
    "w10": "urn:schemas-microsoft-com:office:word",
    "wps": _OFFICE + "wordprocessingShape", "wpg": _OFFICE + "wordprocessingGroup",
    "wp14": _OFFICE + "wordprocessingDrawing", "w14": _OFFICE + "wordml",
}
# Restrict the grammar to drawing geometry, formatting and empty text slots.
_TAGS = {
    "w": """r p pPr rPr drawing pict txbxContent t spacing jc ind sz szCs b bCs i iCs
        color rFonts noProof lang u strike dstrike kern position vanish highlight
        vertAlign caps smallCaps tab tabs noBreakHyphen lastRenderedPageBreak br cr
        keepLines keepNext widowControl contextualSpacing shd pStyle rStyle""",
    "mc": "AlternateContent Choice Fallback",
    "wp": """anchor inline simplePos extent effectExtent positionH positionV posOffset
        align docPr cNvGraphicFramePr wrapNone wrapSquare wrapTopAndBottom wrapTight
        wrapThrough wrapPolygon start lineTo""",
    "a": """graphic graphicData graphicFrameLocks picLocks blip blipFill srcRect stretch
        fillRect tile xfrm off ext chExt chOff prstGeom custGeom avLst gdLst gd ahLst
        cxnLst rect pathLst path moveTo lnTo arcTo close pt quadBezTo cubicBezTo ln
        solidFill noFill schemeClr srgbClr prstClr sysClr prstDash prstTxWarp alpha
        noAutofit spAutoFit normAutofit grpSpLocks spLocks headEnd tailEnd round bevel
        miter effectLst lumMod lumOff tint shade""",
    "pic": "pic nvPicPr cNvPr cNvPicPr blipFill spPr",
    "wpg": "wgp grpSp grpSpPr cNvGrpSpPr cNvPr",
    "wps": "wsp cNvPr cNvSpPr spPr txbx bodyPr",
    "v": "group shape shapetype path textbox stroke imagedata formulas f fill line rect oval",
    "o": "lock", "w10": "anchorlock wrap",
}
_ALLOWED = {f"{{{_NS[ns]}}}{name}" for ns, names in _TAGS.items() for name in names.split()}
_ATTRS = set("""val space left right before after line lineRule hanging firstLine ascii hAnsi
    eastAsia cs eastAsiaTheme asciiTheme hAnsiTheme cstheme hint bidi rsidR rsidRDefault rsidRPr
    id name cx cy x y l t r b w h cstate prst fmla Requires aspectratio ext anchorId editId
    coordsize coordorigin spid eqn arrowok connecttype extrusionok gradientshapeok
    fillcolor filled path stroked strokeweight strokecolor preferrelative dashstyle joinstyle
    inset anchorx anchory type allowOverlap behindDoc distB distL distR distT layoutInCell
    locked relativeHeight simplePos relativeFrom bIns lIns rIns tIns rtlCol wrap txBox
    wrapText edited noChangeAspect noChangeArrowheads noChangeShapeType noMove noResize
    noRot noSelect rot flipH flipV dpi bwMode cap cmpd algn fill stroke endCnx startCnx
    hidden anchor anchorCtr upright vert rtl noGrp noEditPoints noTextEdit noAdjustHandles
    noCrop useLocalDpi spt""".split())
_URI = {_NS[k] for k in ("pic", "wpg", "wps")}
_DELETED = {"title", "descr", "alt", "gfxdata"}
_VML_IMAGE = f"{{{_VML}}}imagedata"
_BLIP = qn("a:blip")
_REF = {_BLIP: qn("r:embed"), _VML_IMAGE: qn("r:id")}
_SLOT = re.compile(r"1(?:,\d{1,10}:[a-f0-9]{10})*")
_FALLBACK = f"{{{_MC}}}Fallback"
_RUN_CHILDREN = {qn("w:rPr"), qn("w:lastRenderedPageBreak"), qn("w:drawing"),
                 qn("w:pict"), f"{{{_MC}}}AlternateContent"}
_SHAPES = {f"{{{_VML}}}{key}" for key in ("shape", "group", "rect", "oval", "line")}


def _check_node(node, count: int) -> None:
    if node.tag not in _ALLOWED or (node.tail or "").strip():
        raise LmdError(_ERROR)
    text = node.text or ""
    if node.tag == qn("wp:posOffset"):
        if not re.fullmatch(r"-?\d+", text):
            raise LmdError(_ERROR)
    elif node.tag == qn("wp:align"):
        if text not in {"top", "bottom", "left", "right", "inside", "outside", "center"}:
            raise LmdError(_ERROR)
    elif text.strip() or (node.tag == qn("w:t") and (text or len(node))):
        raise LmdError(_ERROR)
    if node.tag == qn("w:p") and node.getparent().tag != qn("w:txbxContent"):
        raise LmdError(_ERROR)
    if node.tag == qn("w:t") and (node.getparent().tag != qn("w:r") or
                                 node.getparent().getparent().tag != qn("w:p")):
        raise LmdError(_ERROR)
    if node.tag in _REF and _REF[node.tag] not in node.attrib:
        raise LmdError(_ERROR)
    for attr, value in node.attrib.items():
        key = etree.QName(attr)
        if key.namespace == _NS["r"]:
            if attr != _REF.get(node.tag) or not re.fullmatch(r"[0-9]{1,8}", value) or int(value) >= count:
                raise LmdError(_ERROR)
        elif attr == "uri":
            if node.tag != qn("a:graphicData") or value not in _URI:
                raise LmdError(_ERROR)
        elif attr == "style":
            for declaration in value.split(";"):
                if declaration.strip() and not re.fullmatch(r"[\w-]+\s*:[\w.%, +\-]+", declaration.strip()):
                    raise LmdError(_ERROR)
        elif (key.namespace not in {None, _NS["w"], _NS["wp14"], _NS["w14"], _NS["o"],
                                    _NS["v"], _NS["xml"]} or key.localname not in _ATTRS
              or not re.fullmatch(r"[\w +.,%#@-]*", value)):
            raise LmdError(_ERROR)


def _read(properties: dict) -> tuple[list, set[int], set[int]]:
    if not isinstance(properties, dict) or set(properties) != {"main", "count", "text", "runs"}:
        raise LmdError(_ERROR)
    main, count, runs = properties["main"], properties["count"], properties["runs"]
    if (type(main) is not int or type(count) is not int or not 0 <= main < count
            or type(properties["text"]) is not bool or not isinstance(runs, list) or not runs):
        raise LmdError(_ERROR)
    parsed = []
    images, labels = set(), set()
    for item in runs:
        if (not isinstance(item, dict) or set(item) != {"xml", "boxes", "after"}
                or not isinstance(item["xml"], str) or not isinstance(item["boxes"], list)
                or type(item["after"]) is not bool or "<!DOCTYPE" in item["xml"] or "<?" in item["xml"]):
            raise LmdError(_ERROR)
        try:
            root = etree.fromstring(item["xml"].encode(), etree.XMLParser(resolve_entities=False, no_network=True))
        except (ValueError, etree.XMLSyntaxError) as exc:
            raise LmdError(_ERROR) from exc
        paragraphs = list(root.iter(qn("w:p")))
        if (root.tag != qn("w:r") or root.getroottree().docinfo.doctype or root.getprevious() is not None
                or root.getnext() is not None or len(item["boxes"]) != len(paragraphs)
                or any(child.tag not in _RUN_CHILDREN for child in root)
                or next(root.iter(qn("w:drawing"), qn("w:pict")), None) is None):
            raise LmdError(_ERROR)
        for node in root.iter():
            _check_node(node, count)
            if node.tag == _BLIP:
                index = int(node.get(_REF[node.tag]))
                if index in images:
                    raise LmdError(_ERROR)
                images.add(index)
            elif node.tag == _VML_IMAGE and int(node.get(_REF[node.tag])) not in images:
                raise LmdError(_ERROR)
        for node, box in zip(paragraphs, item["boxes"], strict=True):
            if (not isinstance(box, list) or len(box) != 2 or type(box[0]) is not int
                    or not -1 <= box[0] < count or not isinstance(box[1], str) or not _SLOT.fullmatch(box[1])
                    or box[1].count(",") != len(node.findall("w:r/w:t", _NS))):
                raise LmdError(_ERROR)
            if box[0] >= 0:
                fallback = next(node.iterancestors(_FALLBACK), None) is not None
                if fallback != (box[0] in labels):
                    raise LmdError(_ERROR)
                labels.add(box[0])
        parsed.append((parse_xml(etree.tostring(root)), item))
    # Every generated paragraph must have exactly one destination. A drawing
    # without an image or a label occupies a single empty host paragraph.
    bound = images | labels
    if images & labels or (properties["text"] and main in bound):
        raise LmdError(_ERROR)
    occupied = len(bound) + int(properties["text"])
    if count != max(1, occupied):
        raise LmdError(_ERROR)
    return parsed, images, labels


def validate_drawings(properties: dict) -> None:
    """Validate every fragment before it may enter a generated Word document."""
    if properties != {}:
        _read(properties)


def drawing_main(original: Paragraph, generated: list[Paragraph]) -> int:
    """Choose the host paragraph whose paragraph and run styles should be restored."""
    if original.text:
        # If a frame and the host have identical labels, use their relative order.
        trailing = original._p.xpath("./w:r[.//w:drawing or .//w:pict]/following-sibling::w:r/w:t")
        indices = range(len(generated))
        for i in reversed(indices) if trailing else indices:
            if generated[i].text == original.text:
                return i
    return 0


def _image(paragraph: Paragraph) -> str:
    ids = paragraph._p.xpath(".//a:blip/@r:embed")
    if len(ids) != 1:
        raise LmdError(_ERROR)
    rel = paragraph.part.rels.get(ids[0])
    if not rel or rel.reltype != RT.IMAGE or rel.is_external:
        raise LmdError(_ERROR)
    return ids[0]


def _compatible(generated: list[Paragraph], properties: dict, images: set[int], labels: set[int]) -> bool:
    """Skip stale bindings if the editor added a formula, a break or a new paragraph."""
    if len(generated) != properties["count"]:
        return False
    for index, paragraph in enumerate(generated):
        p = paragraph._p
        if index and generated[index - 1]._p.getnext() is not p:
            return False
        if p.xpath('.//m:oMath | .//m:oMathPara | .//w:br[@w:type="column" or @w:type="page"]'):
            return False
        if index not in images and p.xpath(".//w:drawing | .//w:pict"):
            return False
        if properties["text"] and index == properties["main"]:
            continue
        if p.xpath("./w:pPr/w:sectPr | ./*[not(self::w:pPr or self::w:r)]"):
            return False
        if index in images:
            if (len(p.xpath("./w:r/w:drawing/wp:inline//a:blip/@r:embed")) != 1
                    or len(p.xpath(".//w:drawing")) != 1
                    or p.xpath("./w:r/*[not(self::w:rPr or self::w:drawing)]")):
                return False
        elif index in labels:
            if p.xpath("./w:r/*[not(self::w:rPr or self::w:t or self::w:tab or self::w:br or self::w:cr)]"):
                return False
        elif p.xpath("./w:r/*[not(self::w:rPr)]"):
            return False
    return True


def capture_drawings(original: Paragraph, generated: list[Paragraph]) -> dict:
    """Bind drawing-only runs to the generated asset and text-box paragraphs."""
    if not generated or not original._p.xpath(".//w:drawing | .//w:pict"):
        return {}
    main = drawing_main(original, generated)
    if original.text and generated[main].text != original.text:
        return {}
    labels = defaultdict(deque)
    images = deque()
    for i, paragraph in enumerate(generated):
        if paragraph._p.xpath(".//a:blip/@r:embed"):
            images.append(i)
        elif (i != main or not original.text) and paragraph.text:
            labels[paragraph.text].append(i)
        elif len(generated) > 1 and (i != main or not original.text):
            return {}
    runs = []
    after = False
    for source in original._p.xpath("./w:r | ./w:hyperlink"):
        if not source.xpath(".//w:drawing | .//w:pict"):
            if source.text and runs and runs[-1]["after"]:
                return {}
            after |= bool(source.text)
            continue
        if source.text or source.tag != qn("w:r"):
            return {}
        run = deepcopy(source)
        boxes = []
        mirrored = defaultdict(deque)
        embedded = deque()
        for node in run.iter():
            if node.tag == qn("w:p"):
                value = node.text
                index = -1
                if value:
                    if next(node.iterancestors(_FALLBACK), None) is not None:
                        if not mirrored[value]:
                            return {}
                        index = mirrored[value].popleft()
                    else:
                        if not labels[value]:
                            return {}
                        index = labels[value].popleft()
                        mirrored[value].append(index)
                spec = strip_paragraph(node, value)
                if spec is None:
                    return {}
                boxes.append([index, spec])
            if node.tag in _REF:
                ref = _REF[node.tag]
                if node.tag == _BLIP:
                    if not images:
                        return {}
                    index = images.popleft()
                    embedded.append(index)
                elif embedded:
                    index = embedded.popleft()
                else:
                    return {}
                node.set(ref, str(index))
            for attr in list(node.attrib):
                local = etree.QName(attr).localname
                if local in _DELETED:
                    del node.attrib[attr]
                elif local == "name":
                    node.set(attr, "Picture")
                elif attr == "id" and node.tag in _SHAPES:
                    # Word often uses the author's shape title as the VML id.
                    spid = node.get(f"{{{_NS['o']}}}spid")
                    if spid:
                        node.set(attr, spid)
                    elif not re.fullmatch(r"_x0000_[si]\d+", node.get(attr)):
                        del node.attrib[attr]
        runs.append({"xml": etree.tostring(run, encoding="unicode", with_tail=False),
                     "boxes": boxes, "after": after})
    if not runs or images or any(labels.values()):
        return {}
    properties = {"main": main, "count": len(generated), "text": bool(original.text), "runs": runs}
    try:
        _, image_indices, label_indices = _read(properties)
    except LmdError:
        return {}
    return properties if _compatible(generated, properties, image_indices, label_indices) else {}


def apply_drawings(generated: list[Paragraph], properties: dict) -> None:
    """Resolve local bindings and then fold one drawing group back into its host."""
    if properties == {}:
        return
    runs, images, labels = _read(properties)
    if not _compatible(generated, properties, images, labels):
        return
    host = generated[properties["main"]]
    parent = host._p.getparent()
    if parent is None or any(p._p.getparent() is not parent for p in generated):
        raise LmdError(_ERROR)
    for run, item in runs:
        for node, (index, spec) in zip(run.iter(qn("w:p")), item["boxes"], strict=True):
            if not fill_paragraph(node, spec, generated[index].text if index >= 0 else ""):
                return
        for node in run.iter(_BLIP, _VML_IMAGE):
            key = _REF[node.tag]
            paragraph = generated[int(node.get(key))]
            node.set(key, _image(paragraph))
            alt = paragraph._p.xpath(".//wp:docPr/@descr")
            if alt:
                if node.tag == _VML_IMAGE:
                    node.set(f"{{{_NS['o']}}}title", alt[0])
                else:
                    drawing = next(node.iterancestors(qn("w:drawing")), None)
                    if drawing is not None:
                        for doc_pr in drawing.iter(qn("wp:docPr")):
                            doc_pr.set("descr", alt[0])
    if not properties["text"]:
        host._p.clear_content()
    position = int(host._p.pPr is not None)
    for run, item in runs:
        if item["after"]:
            host._p.append(run)
        else:
            host._p.insert(position, run)
            position += 1
    for paragraph in generated:
        if paragraph._p is not host._p:
            parent.remove(paragraph._p)

