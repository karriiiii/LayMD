"""Apply literal text edits to an existing Word paragraph, preserving its XML runs."""

import re
from collections import Counter
from collections.abc import Iterator
from difflib import SequenceMatcher
from hashlib import blake2s

from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from lxml.etree import _Element

from .equations import inline_display

_IGNORED = {qn(f"w:{tag}") for tag in (
    "pPr", "rPr", "bookmarkStart", "bookmarkEnd", "proofErr", "lastRenderedPageBreak",
    "commentRangeStart", "commentRangeEnd", "commentReference",
)}
_FIXED = {qn("w:tab"): "\t", qn("w:br"): "\n", qn("w:cr"): "\n"}
# XML cannot contain U+0000, so it unambiguously separates text on either side
# of an inline equation. The marker is never written to the document.
EQUATION = "\x00"
BLOCK_BREAK = "\x01"
_INLINE = qn("m:oMath")
_INVALID = re.compile(r"[\x00-\x08\x0b-\x1f\ud800-\udfff\ufffe\uffff]")
_STAMP = re.compile(r"(\d{1,10}):([0-9a-f]{10})")


def _content(node: _Element) -> Iterator[_Element]:
    """Walk only plain runs and hyperlink labels. Fields and objects are opaque."""
    for child in node:
        if child.tag in _IGNORED:
            continue
        if child.tag in (qn("w:r"), qn("w:hyperlink")):
            yield from _content(child)
        else:
            yield child


def _rewrite(nodes: list[_Element], old: str, new: str) -> list[str]:
    """Keep equal characters in their own runs and map changes to adjacent runs."""
    if not old or len(nodes) == 1:
        return [new] + [""] * (len(nodes) - 1)

    owner = [i for i, node in enumerate(nodes) for _ in node.text or ""]
    parts: list[list[str]] = [[] for _ in nodes]
    # Long repetitive paragraphs are expensive to align character by character.
    matcher = SequenceMatcher(None, old, new, autojunk=len(new) > 4096)
    for op, i, end, j, stop in matcher.get_opcodes():
        if op == "insert":
            # Start-of-word insertions follow the next word's formatting. A suffix
            # at the end of a word stays with the preceding word.
            right = i == 0 or (i < len(old) and old[i - 1].isspace())
            parts[owner[i if right else i - 1]].append(new[j:stop])
        elif op != "delete":
            # For a replacement spanning runs, divide at the old relative run
            # boundaries. Equal spans are the 1:1 case of this same mapping.
            for offset in range(stop - j):
                source = i + offset * (end - i) // (stop - j)
                parts[owner[source]].append(new[j + offset])
    return ["".join(chars) for chars in parts]


def _write(node: _Element, value: str) -> None:
    if (node.text or "") != value:
        node.text = value
        if value.startswith(" ") or value.endswith(" "):
            node.set(qn("xml:space"), "preserve")


def patch_paragraph(element: _Element, before: str, after: str) -> bool:
    r"""Update a simple w:p in place. False guarantees the original XML is unchanged.

    Tabs and line breaks are fixed separators represented by \t and \n. Editing
    the separators or a paragraph with embedded objects requires a full rebuild.
    """
    if element.tag != qn("w:p") or _INVALID.search(after):
        return False

    groups: list[list[_Element]] = [[]]
    visible = []
    separators = []
    for item in _content(element):
        if item.tag == qn("w:t"):
            if len(item) or "\t" in (item.text or "") or "\n" in (item.text or ""):
                return False
            groups[-1].append(item)
            visible.append(item.text or "")
        elif item.tag in _FIXED:
            if item.tag == qn("w:br") and item.get(qn("w:type"), "textWrapping") != "textWrapping":
                return False
            separators.append(_FIXED[item.tag])
            visible.append(_FIXED[item.tag])
            groups.append([])
        else:
            return False

    if "".join(visible) != before or re.findall(r"[\t\n]", after) != separators:
        return False
    if before == after:
        return True
    if not before and not groups[0]:
        run = element.find(qn("w:r"))
        if run is None:
            run = OxmlElement("w:r")
            element.append(run)
        text = OxmlElement("w:t")
        _write(text, after)
        run.append(text)
        return True

    # Stage every change before committing. An uneditable final segment must
    # never leave earlier segments half patched.
    changes = []
    for nodes, new in zip(groups, re.split(r"[\t\n]", after), strict=True):
        old = "".join(node.text or "" for node in nodes)
        if old == new:
            continue
        if not nodes:
            return False
        changes.extend(zip(nodes, _rewrite(nodes, old, new), strict=True))
    for node, value in changes:
        _write(node, value)
    return True


def _direct_text(paragraph: _Element, *, math: bool = False,
                 breaks: bool = False) -> Iterator[tuple[_Element, str | None]]:
    """Match Paragraph.text, including direct hyperlink runs but never nested stories."""
    for child in paragraph:
        if math and child.tag == _INLINE:
            yield child, EQUATION
            continue
        if math and child.tag == qn("m:oMathPara") and inline_display(paragraph):
            for equation in child.findall(_INLINE):
                yield equation, EQUATION
            continue
        if child.tag == qn("w:r"):
            runs = (child,)
        elif child.tag == qn("w:hyperlink"):
            runs = child.iterchildren(qn("w:r"), _INLINE)
        else:
            continue
        for run in runs:
            if run.tag == _INLINE:
                if math:
                    yield run, EQUATION
                continue
            for item in run:
                if item.tag == qn("w:t"):
                    yield item, None
                elif math and item.tag == _INLINE:
                    yield item, EQUATION
                elif item.tag in (qn("w:tab"), qn("w:ptab")):
                    yield item, "\t"
                elif item.tag == qn("w:noBreakHyphen"):
                    yield item, "-"
                elif breaks and item.tag == qn("w:br") and item.get(qn("w:type")) in ("page", "column"):
                    yield item, BLOCK_BREAK
                elif item.tag == qn("w:cr") or (
                    item.tag == qn("w:br") and item.get(qn("w:type"), "textWrapping") == "textWrapping"
                ):
                    yield item, "\n"


def _digest(text: str) -> str:
    return blake2s(text.encode(), digest_size=5).hexdigest()


def math_text(element: _Element, *, breaks: bool = False) -> str:
    return "".join(fixed if fixed is not None else node.text or ""
                   for node, fixed in _direct_text(element, math=True, breaks=breaks))


def strip_paragraph(element: _Element, value: str) -> str | None:
    """Remove this paragraph's text only after verifying the supplied plain text.

    The returned string records Unicode lengths and short hashes, never literal
    text. Tabs and line breaks remain in the XML and do not need slots.
    """
    if element.tag != qn("w:p"):
        return None
    items = list(_direct_text(element, math=EQUATION in value, breaks=BLOCK_BREAK in value))
    if "".join(fixed if fixed is not None else node.text or "" for node, fixed in items) != value:
        return None
    stamps = ["3" if BLOCK_BREAK in value else "2" if EQUATION in value else "1"]
    for node, fixed in items:
        if fixed is None:
            text = node.text or ""
            stamps.append(f"{len(text)}:{_digest(text)}")
            node.text = None
    return ",".join(stamps)


def _restore_span(stamps: list[tuple[int, str]], value: str) -> list[str]:
    """Anchor identical fragments at both ends and uniquely in the middle."""
    left, right = 0, len(stamps)
    start, end = 0, len(value)
    parts = [""] * right
    while left < right:
        size, digest = stamps[left]
        piece = value[start:start + size]
        if len(piece) != size or _digest(piece) != digest:
            break
        parts[left] = piece
        start += size
        left += 1
    while left < right:
        size, digest = stamps[right - 1]
        if size > end - start or _digest(value[end - size:end]) != digest:
            break
        parts[right - 1] = value[end - size:end]
        end -= size
        right -= 1
    if start == end:
        return parts
    if left == right:
        # Plain insertion at an existing run boundary.
        extra = value[start:end]
        if left == 0 or (left < len(parts) and start and value[start - 1].isspace()):
            parts[left] = extra + parts[left]
        else:
            parts[left - 1] += extra
        return parts
    # Anchor uniquely occurring unchanged middle runs (e.g., punctuation/prose between two edits).
    if right - left >= 2 and (end - start) <= 4096:
        stamp_counts = Counter(stamps[left:right])
        candidates = sorted(
            (
                (k, stamps[k][0], stamps[k][1])
                for k in range(left, right)
                if stamp_counts[stamps[k]] == 1 and 2 <= stamps[k][0] <= end - start
            ),
            key=lambda item: item[1],
            reverse=True,
        )
        for k, size, digest in candidates:
            hit = -1
            unique = False
            for pos in range(start, end - size + 1):
                if _digest(value[pos:pos + size]) == digest:
                    if hit >= 0:
                        unique = False
                        break
                    hit = pos
                    unique = True
            if unique:
                parts[k] = value[hit:hit + size]
                if k > left:
                    left_parts = _restore_span(stamps[left:k], value[start:hit])
                    for i, piece in enumerate(left_parts, left):
                        parts[i] = piece
                elif hit > start:
                    extra_l = value[start:hit]
                    if left == 0 or (start > 0 and value[start - 1].isspace()):
                        parts[k] = extra_l + parts[k]
                    else:
                        parts[left - 1] += extra_l
                if k + 1 < right:
                    right_parts = _restore_span(stamps[k + 1:right], value[hit + size:end])
                    for i, piece in enumerate(right_parts, k + 1):
                        parts[i] = piece
                elif hit + size < end:
                    extra_r = value[hit + size:end]
                    if right == len(parts) or (hit + size < len(value) and value[hit + size].isspace()):
                        parts[k] += extra_r
                    else:
                        parts[right] = extra_r + parts[right]
                return parts
    total = sum(size for size, _ in stamps[left:right])
    offset, cursor = 0, start
    for i in range(left, right):
        offset += stamps[i][0]
        boundary = start + round((end - start) * offset / total) if total else end
        parts[i] = value[cursor:boundary]
        cursor = boundary
    return parts


def fill_paragraph(element: _Element, spec: str, value: str) -> bool:
    """Hydrate a stripped paragraph, preserving its original text-node boundaries."""
    version, *tokens = spec.split(",")
    math = version in ("2", "3")
    breaks = version == "3"
    if version not in ("1", "2", "3") or element.tag != qn("w:p"):
        return False
    visible = value.replace(EQUATION, "") if math else value
    if _INVALID.search(visible.replace(BLOCK_BREAK, "") if breaks else visible):
        return False
    stamps = []
    for token in tokens:
        match = _STAMP.fullmatch(token)
        if match is None:
            return False
        stamps.append((int(match[1]), match[2]))

    nodes = []
    parts = []
    offset = 0
    exact = True
    groups = [0]
    separators = []
    for node, fixed in _direct_text(element, math=math, breaks=breaks):
        if fixed is not None:
            exact &= value.startswith(fixed, offset)
            offset += len(fixed)
            separators.append(fixed)
            groups.append(len(nodes))
            continue
        if len(nodes) >= len(stamps) or node.text:
            return False
        size, digest = stamps[len(nodes)]
        piece = value[offset:offset + size]
        exact &= len(piece) == size and _digest(piece) == digest
        offset += size
        nodes.append(node)
        parts.append(piece)
    if len(nodes) != len(stamps):
        return False
    if exact and offset == len(value):
        # Unedited drawings, fields and other non-text XML need no special handling.
        for node, piece in zip(nodes, parts, strict=True):
            node.text = piece or None
        return True

    for item in _content(element):
        if math and item.tag in (_INLINE, qn("m:oMathPara")):
            continue
        if breaks and item.tag == qn("w:br") and item.get(qn("w:type")) in ("page", "column"):
            continue
        if item.tag not in _FIXED and item.tag != qn("w:t"):
            return False
        if item.tag == qn("w:br") and item.get(qn("w:type"), "textWrapping") != "textWrapping":
            return False
    if re.findall(r"[\t\n\x00\x01]", value) != separators:
        return False
    if not nodes:
        return patch_paragraph(element, "".join(separators), value)
    groups.append(len(nodes))
    parts = []
    for i, text in enumerate(re.split(r"[\t\n\x00\x01]", value)):
        span = stamps[groups[i]:groups[i + 1]]
        if not span and text:
            return False
        parts.extend(_restore_span(span, text))
    for node, piece in zip(nodes, parts, strict=True):
        _write(node, piece)
    return True
