"""Restore Word table formatting while retaining the generated cells and paragraphs."""

import json
import re
from copy import deepcopy
from hashlib import sha256

from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.table import Table

from .errors import LmdError

# The property grammar contains names and scalar attributes only. Never ingest
# an XML fragment from a project or store the text of a table cell.
_W = qn("w:")
_MARGINS = {"top", "left", "start", "bottom", "right", "end"}
_EDGES = _MARGINS | {"insideH", "insideV"}
_TABLE = {
    "tblW", "jc", "tblCellSpacing", "tblInd", "tblBorders", "shd", "tblLayout", "tblCellMar", "tblLook",
}
_CHILDREN = {
    "tblPr": _TABLE | {
        "tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize", "tblStyleColBandSize",
    },
    "tblGrid": {"gridCol"},
    "tblPrEx": _TABLE,
    "trPr": {
        "cnfStyle", "divId", "gridBefore", "gridAfter", "wBefore", "wAfter", "cantSplit", "trHeight",
        "tblHeader", "tblCellSpacing", "jc", "hidden",
    },
    "tcPr": {
        "cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge", "tcBorders", "shd", "noWrap", "tcMar",
        "textDirection", "tcFitText", "vAlign", "hideMark",
    },
    "tblBorders": _EDGES,
    "tcBorders": _EDGES | {"tl2br", "tr2bl"},
    "tblCellMar": _MARGINS,
    "tcMar": _MARGINS,
}
_LOOK = {"val", "firstRow", "lastRow", "firstColumn", "lastColumn", "noHBand", "noVBand"}
_COLOR = {"color", "themeColor", "themeTint", "themeShade"}
_BORDER = _COLOR | {"val", "sz", "space", "shadow", "frame"}
_WIDTH = {"w", "type"}
_ATTRIBUTES = {
    "tblLook": _LOOK,
    "cnfStyle": _LOOK | {
        "oddVBand", "evenVBand", "oddHBand", "evenHBand", "firstRowFirstColumn", "firstRowLastColumn",
        "lastRowFirstColumn", "lastRowLastColumn",
    },
    "tblpPr": {
        "leftFromText", "rightFromText", "topFromText", "bottomFromText", "vertAnchor", "horzAnchor",
        "tblpXSpec", "tblpX", "tblpYSpec", "tblpY",
    },
    "tblLayout": {"type"},
    "trHeight": {"val", "hRule"},
    "gridCol": {"w"},
    "shd": _COLOR | {"val", "fill", "themeFill", "themeFillTint", "themeFillShade"},
    **{tag: _WIDTH for tag in ("tblW", "tcW", "tblInd", "tblCellSpacing", "wBefore", "wAfter")},
}
_ROOTS = {"tblPr", "tblGrid", "tblPrEx", "trPr", "tcPr"}
_VALUE = re.compile(r"[\w.+%-]{1,255}")
_MEASURE = re.compile(r"[+-]?\d{1,10}(?:\.\d+)?(?:mm|cm|in|pt|pc|pi|%)?")
_INVALID = "Некорректные свойства оформления таблицы Word"


def _attributes(parent: str, tag: str) -> set[str]:
    if parent in ("tblBorders", "tcBorders"):
        return _BORDER
    if parent in ("tblCellMar", "tcMar"):
        return _WIDTH
    return _ATTRIBUTES.get(tag, set() if tag in _CHILDREN else {"val"})


def _encode(element, parent: str) -> list:
    result = []
    for child in element:
        if not isinstance(child.tag, str) or not child.tag.startswith(_W):
            continue
        tag = child.tag[len(_W):]
        if tag not in _CHILDREN.get(parent, ()):
            continue
        allowed = _attributes(parent, tag)
        values = {k[len(_W):]: v for k, v in child.attrib.items()
                  if k.startswith(_W) and k[len(_W):] in allowed}
        item = [tag, values]
        if tag in _CHILDREN:
            item.append(_encode(child, tag))
        result.append(item)
    return result


def _decode(parent: str, entries: list):
    if not isinstance(entries, list):
        raise LmdError(_INVALID)
    root = OxmlElement("w:" + parent)
    for item in entries:
        if not isinstance(item, list) or len(item) not in (2, 3):
            raise LmdError(_INVALID)
        tag, attrs = item[:2]
        if (not isinstance(tag, str) or tag not in _CHILDREN[parent] or not isinstance(attrs, dict)
                or (len(item) == 3) != (tag in _CHILDREN)):
            raise LmdError(_INVALID)
        if tag == "gridSpan":
            span = attrs.get("val")
            if not isinstance(span, str) or not re.fullmatch(r"\d{1,2}", span) or not 1 <= int(span) <= 63:
                raise LmdError(_INVALID)
        node = _decode(tag, item[2]) if len(item) == 3 else OxmlElement("w:" + tag)
        allowed = _attributes(parent, tag)
        for key, value in attrs.items():
            if key not in allowed or not isinstance(value, str) or not _VALUE.fullmatch(value):
                raise LmdError(_INVALID)
            if key in ("w", "space", "sz") or (tag == "trHeight" and key == "val"):
                if not _MEASURE.fullmatch(value):
                    raise LmdError(_INVALID)
            node.set(qn("w:" + key), value)
        root.append(node)
    return root


def _slots(table: Table):
    tbl = table._tbl
    yield tbl, "tblPr"
    yield tbl, "tblGrid"
    for row in tbl.tr_lst:
        yield row, "tblPrEx"
        yield row, "trPr"
        for cell in row.tc_lst:
            yield cell, "tcPr"


def _snapshot(table: Table) -> list:
    result = []
    for owner, tag in _slots(table):
        node = owner.find(qn("w:" + tag))
        result.append([tag, _encode(node, tag) if node is not None else None])
    return result


def _fingerprint(snapshot: list) -> str:
    # Includes physical cell counts, grid widths, spans and all generated formatting,
    # but remains unchanged after text edits and paragraph style changes.
    value = json.dumps(snapshot, sort_keys=True, separators=(",", ":"))
    return sha256(value.encode()).hexdigest()


def capture_table(original: Table, generated: Table) -> dict:
    """Record only formatting differences for a matching physical table grid."""
    source = _snapshot(original)
    baseline = _snapshot(generated)
    if source[0][1] is None or source[1][1] is None:
        return {}
    if [tag for tag, _ in source] != [tag for tag, _ in baseline]:
        return {}
    changes = [[index, *item] for index, item in enumerate(source) if item != baseline[index]]
    if not changes:
        return {}
    result = {"generated": _fingerprint(baseline), "changes": changes}
    validate_table_properties(result)
    return result


def _read(properties: dict):
    if (not isinstance(properties, dict) or set(properties) != {"generated", "changes"}
            or not isinstance(properties["generated"], str)
            or not re.fullmatch("[a-f0-9]{64}", properties["generated"])
            or not isinstance(properties["changes"], list)):
        raise LmdError(_INVALID)
    previous = -1
    for change in properties["changes"]:
        if not isinstance(change, list) or len(change) != 3:
            raise LmdError(_INVALID)
        index, tag, entries = change
        if (type(index) is not int or index <= previous or not isinstance(tag, str)
                or tag not in _ROOTS or (tag in ("tblPr", "tblGrid") and entries is None)):
            raise LmdError(_INVALID)
        previous = index
        yield index, tag, _decode(tag, entries) if entries is not None else None


def validate_table_properties(properties: dict) -> None:
    """Reject anything outside the supported table formatting grammar."""
    if properties != {}:
        for _ in _read(properties):
            pass


def apply_table(generated: Table, properties: dict) -> None:
    """Leave YAML changes intact when the original formatting no longer applies."""
    if properties == {}:
        return
    changes = list(_read(properties))
    if _fingerprint(_snapshot(generated)) != properties["generated"]:
        return
    slots = list(_slots(generated))
    if any(i >= len(slots) or slots[i][1] != tag for i, tag, _ in changes):
        raise LmdError(_INVALID)
    for i, tag, replacement in changes:
        owner, _ = slots[i]
        existing = owner.find(qn("w:" + tag))
        if existing is not None:
            owner.remove(existing)
        if replacement is not None:
            after_ex = tag == "trPr" and owner.find(qn("w:tblPrEx")) is not None
            owner.insert(1 if tag == "tblGrid" or after_ex else 0, replacement)


def _grid(table: Table) -> str:
    # A merge can move the physical index of subsequent cells within a row.
    return _fingerprint([[[tc.grid_span, tc.vMerge] for tc in row.tc_lst] for row in table._tbl.tr_lst])


def _break_count(paragraph) -> int | None:
    """Only split plain runs. Standalone math objects move intact between runs."""
    if paragraph.xpath(
        "./w:pPr/w:sectPr | ./*[not(self::w:pPr or self::w:r or self::m:oMath or self::m:oMathPara)]"
        " | ./w:r/*[not(self::w:rPr or self::w:t or self::w:tab or self::w:br)]"
        " | ./w:r/w:br[@w:type and @w:type != 'textWrapping']"
    ):
        return None
    return len(paragraph.xpath("./w:r/w:br"))


def capture_paragraph_breaks(original: Table, generated: Table) -> dict:
    """Map each Word paragraph boundary to its ordinal among all rendered line breaks."""
    if not original._tbl.xpath("./w:tr/w:tc/w:p[2]"):
        return {}
    grid = _grid(generated)
    if _grid(original) != grid:
        return {}
    cells = []
    targets = generated._tbl.xpath("./w:tr/w:tc")
    for index, source in enumerate(original._tbl.xpath("./w:tr/w:tc")):
        parts = source.p_lst
        target = targets[index].p_lst
        if len(parts) < 2 or len(target) != 1 or source.xpath("./w:tbl"):
            continue
        if "\n".join(p.text for p in parts) != target[0].text:
            continue
        positions = []
        total = 0
        for i, part in enumerate(parts):
            if i:
                positions.append(total)
                total += 1
            total += part.text.count("\n")
        if total == _break_count(target[0]):
            cells.append([index, total, positions])
    return {"grid": grid, "count": len(targets), "cells": cells} if cells else {}


def validate_paragraph_breaks(properties: dict) -> None:
    if properties == {}:
        return
    if (not isinstance(properties, dict) or set(properties) != {"grid", "count", "cells"}
            or not isinstance(properties["grid"], str) or not re.fullmatch("[a-f0-9]{64}", properties["grid"])
            or type(properties["count"]) is not int or not isinstance(properties["cells"], list)
            or not properties["cells"]):
        raise LmdError(_INVALID)
    previous = -1
    for cell in properties["cells"]:
        if not isinstance(cell, list) or len(cell) != 3:
            raise LmdError(_INVALID)
        index, total, positions = cell
        if (type(index) is not int or not previous < index < properties["count"] or type(total) is not int
                or not isinstance(positions, list) or not positions):
            raise LmdError(_INVALID)
        previous = index
        last = -1
        for position in positions:
            if type(position) is not int or not last < position < total:
                raise LmdError(_INVALID)
            last = position


def _split_paragraph(paragraph, marker) -> None:
    """Move the suffix after one break. Only the run containing it can need splitting."""
    following = OxmlElement("w:p")
    if paragraph.pPr is not None:
        following.append(deepcopy(paragraph.pPr))
    run = marker.getparent()
    if marker.getnext() is not None:
        suffix = following.add_r()
        suffix.attrib.update(run.attrib)
        if run.rPr is not None:
            suffix.append(deepcopy(run.rPr))
        suffix.extend(list(marker.itersiblings()))
    following.extend(list(run.itersiblings()))
    run.remove(marker)
    if len(run) == int(run.rPr is not None):
        paragraph.remove(run)
    paragraph.addnext(following)


def apply_paragraph_breaks(generated: Table, properties: dict) -> None:
    """Use the edited text. Preserve manual line breaks and skip incompatible cells."""
    validate_paragraph_breaks(properties)
    if not properties or _grid(generated) != properties["grid"]:
        return
    cells = generated._tbl.xpath("./w:tr/w:tc")
    if len(cells) != properties["count"]:
        return
    for index, total, positions in properties["cells"]:
        paragraphs = cells[index].p_lst
        if len(paragraphs) == 1 and _break_count(paragraphs[0]) == total:
            markers = paragraphs[0].xpath("./w:r/w:br")
            # Work backwards so every earlier marker stays in the first paragraph.
            for position in reversed(positions):
                _split_paragraph(paragraphs[0], markers[position])
