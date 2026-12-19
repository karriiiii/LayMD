"""Bind an empty Word layout to the editable content of an LMD project.

Version 3 records per-cell node groups, role digests, and section snapshots so:
  - unchanged projects (and text/table/formula/image edits) use the fast exact path;
  - structural edits (insert, delete, reorder, changed role/layout/section) reuse
    original Word XML verbatim for every untouched cell group and render only the
    changed/added cells through the standard LMD renderers.
"""

from __future__ import annotations

import json
from collections import Counter, defaultdict, deque
from copy import deepcopy
from dataclasses import dataclass
from hashlib import sha256
from pathlib import Path
from typing import TYPE_CHECKING, Annotated

from docx.document import Document
from docx.image.image import Image as DocxImage
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph
from lxml import etree
from pydantic import Field

from .equations import equation_source
from .errors import LmdError
from .models.layout import Schema
from .models.manifest import DocumentCell, FormulaCell, ImageCell, PageBreakCell, TableCell, TextCell
from .word_text import BLOCK_BREAK, EQUATION, _STAMP, fill_paragraph, math_text, strip_paragraph

if TYPE_CHECKING:
    from .loader.resolver import Project

_DIRECTORY = "word-layout"
_PORTABLE = (
    "Для сборки только по layout.yaml укажите word_layout: false в manifest.yaml "
    "или выполните lmd portable."
)
_MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
_A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
_WP = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}"
_PIC = "{http://schemas.openxmlformats.org/drawingml/2006/picture}"
_R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
_SEPARATORS = {"math_inline": EQUATION, "hardbreak": "\n", "softbreak": " "}
Digest = Annotated[str, Field(pattern=r"^[0-9a-f]{64}$")]


class Binding(Schema):
    paragraph: int = Field(ge=0)
    slot: int = Field(ge=0)
    runs: str
    lines: list[Annotated[int, Field(ge=0)] | None] = Field(default_factory=list)


class CellGroup(Schema):
    """Contiguous group of manifest cells bound to one or more top-level w:body nodes."""

    cells: list[str] = Field(min_length=1)
    nodes: list[int] = Field(min_length=1)
    structure: Digest
    roles: list[str] = Field(default_factory=list)
    bindings: list[Binding] = Field(default_factory=list)
    equations: list[Digest] = Field(default_factory=list)


class SectionSnap(Schema):
    name: str
    layout_hash: Digest
    sect_pr_index: int = Field(ge=0)


class LayoutIndex(Schema):
    version: int = Field(ge=1, le=3)
    structure: Digest
    parts: dict[str, Digest]
    media: dict[str, str]
    bindings: list[Binding]
    equations: list[Digest] = Field(default_factory=list)
    groups: list[CellGroup] = Field(default_factory=list)
    roles: dict[str, Digest] = Field(default_factory=dict)
    sections: list[SectionSnap] = Field(default_factory=list)
    captions_hash: Digest | None = None
    media_cells: dict[str, list[str]] = Field(default_factory=dict)
    image_hashes: dict[str, Digest] = Field(default_factory=dict)


def _hash_json(obj) -> str:
    raw = json.dumps(obj, sort_keys=True, ensure_ascii=False, separators=(",", ":"))
    return sha256(raw.encode("utf-8")).hexdigest()


def _equation_hash(value: str) -> str:
    return sha256(value.encode("utf-8")).hexdigest()


def _role_hashes(project: Project) -> dict[str, str]:
    return {
        name: _hash_json(rule.model_dump(mode="json"))
        for name, rule in project.layout.block_rules.items()
    }


def _captions_hash(project: Project) -> str:
    return _hash_json(project.layout.captions.model_dump(mode="json"))


def _page_layout_hash(project: Project, name: str) -> str:
    return _hash_json(project.layout.page_layouts[name].model_dump(mode="json"))


def _section_plan(project: Project) -> list[tuple[int, str]]:
    """Return (first_cell_index, page_layout_name) for each section in manifest order."""
    cells = project.manifest.cells
    active = (cells[0].page_layout if cells else None) or project.manifest.default_page_layout
    plan = [(0, active)]
    for i, cell in enumerate(cells):
        if i == 0:
            continue
        changed = (cell.page_layout is not None and cell.page_layout != active) or cell.new_section
        if changed:
            active = cell.page_layout or active
            plan.append((i, active))
    return plan


def _cell_payload(
    project: Project, cell: DocumentCell, captions: Counter, *, include_layout_caption: bool = True,
) -> tuple[list[str], list, int, set[str], list[str]]:
    """Return (slots, structure_items, equation_count, roles_used, equation_sources)."""
    values: list[str] = []
    struct: list = [cell.model_dump(mode="json", exclude={"content", "source", "data", "caption", "latex"})]
    eq_count = 0
    roles: set[str] = set()
    if cell.role:
        roles.add(cell.role)

    def add(value: str):
        struct.append(bool(value))
        if value:
            values.append(value)

    if isinstance(cell, TextCell):
        roles.add(cell.role or "body")
        for r in cell.block_roles:
            if r:
                roles.add(r)
        for node in project.markdown[cell.id].walk():
            if node.type not in ("root", "inline"):
                struct.append([node.type, node.tag, node.attrs])
            if node.type == "heading":
                roles.add(node.tag if node.tag in project.layout.block_rules else "h3")
            elif node.type == "blockquote":
                roles.add("quote")
            elif node.type in ("fence", "code_block"):
                roles.add("code")
                add(node.content.removesuffix("\n"))
            elif node.type == "math_block":
                eq_count += 1
                if "formula" in project.layout.block_rules:
                    roles.add("formula")
            elif node.type == "math_inline":
                eq_count += 1
            elif node.type == "table":
                roles.update(("table_header", "table_cell"))
            elif node.type == "inline":
                add("".join(
                    _SEPARATORS.get(n.type, n.content) for n in node.walk()
                    if n.type in _SEPARATORS or n.type in ("text", "code_inline")
                ))
    elif isinstance(cell, FormulaCell):
        eq_count = 1
        roles.add(cell.role or ("formula" if "formula" in project.layout.block_rules else "body"))
    elif isinstance(cell, (TableCell, ImageCell)):
        kind = "table" if isinstance(cell, TableCell) else "figure"
        if cell.caption:
            roles.add("caption")
            captions[kind] += 1
            struct.append(getattr(project.layout.captions, kind).position)
            if include_layout_caption:
                template = getattr(project.layout.captions, kind).template
                add(template.format(index=captions[kind], title=cell.caption))
            else:
                add(cell.caption)
        if isinstance(cell, TableCell):
            data = project.tables[cell.id]
            roles.update(("table_header", "table_cell"))
            struct.append(data.model_dump(exclude={"headers", "rows"}))
            for group in (data.headers, data.rows):
                struct.append(len(group))
                for row in group:
                    struct.append(len(row))
                    for entry in row:
                        if entry.role:
                            roles.add(entry.role)
                        struct.append(entry.model_dump(exclude={"text"}))
                        text = str(entry.text if entry.text is not None else "")
                        if text in project.table_parts:
                            parts = project.table_parts[text]
                            if any(k != "text" for k, _ in parts):
                                struct.append([k for k, _ in parts])
                            eq_count += sum(1 for k, _ in parts if k in ("math_inline", "math_block"))
                            has_text_or_inline = any(
                                (k == "text" and val.strip()) or k == "math_inline" for k, val in parts
                            )
                            text = "".join(
                                val if k == "text"
                                else EQUATION if (k == "math_inline" or (k == "math_block" and has_text_or_inline))
                                else ""
                                for k, val in parts
                            )
                        for line in text.split("\n"):
                            add(line)
        else:
            # Image bytes are intentionally excluded so replacing PNG/JPEG keeps layout intact.
            pass
    elif isinstance(cell, PageBreakCell):
        pass

    return values, struct, eq_count, roles, []


def _content(project: Project, *, include_image_hashes: bool = False) -> tuple[list[str], str]:
    """Stable text slots and a fingerprint of everything that affects their meaning."""
    values: list[str] = []
    structure = [project.layout.model_dump(mode="json")]
    captions: Counter = Counter()
    for cell in project.manifest.cells:
        c_vals, c_struct, _, _, _ = _cell_payload(project, cell, captions)
        values.extend(c_vals)
        structure.extend(c_struct)
        if include_image_hashes and isinstance(cell, ImageCell):
            structure.append(sha256(project.images[cell.id]).hexdigest())
    return values, _hash_json(structure)


def _content_v3_global(project: Project) -> tuple[list[str], str]:
    """Global structure fingerprint excluding image byte hashes (allows image replacement)."""
    return _content(project, include_image_hashes=False)


def _cell_group_signature(project: Project, cell_ids: list[str]) -> tuple[str, list[str]]:
    by_id = {c.id: c for c in project.manifest.cells}
    dummy_captions: Counter = Counter()
    items = []
    roles: set[str] = set()
    for cid in cell_ids:
        cell = by_id[cid]
        _, c_struct, _, c_roles, _ = _cell_payload(
            project, cell, dummy_captions, include_layout_caption=False,
        )
        items.append(c_struct)
        roles.update(c_roles)
    return _hash_json(items), sorted(roles)


def _match(document: Document, texts: list[str]) -> list[Binding]:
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


def _bind_equations(document: Document, project: Project) -> list[str]:
    originals = [equation_source(e) for e in document.element.body.iter(qn("m:oMath"))]
    if originals != project.equations.order:
        raise LmdError("Не удалось сопоставить формулы Word. Повторите импорт без --preserve-word.")
    return [_equation_hash(source) for source in originals]


def _validate_binding_spec(spec: str) -> None:
    parts = spec.split(",")
    if not parts or parts[0] not in ("1", "2", "3"):
        raise LmdError("Повреждена карта абзацев Word.")
    for token in parts[1:]:
        if _STAMP.fullmatch(token) is None:
            raise LmdError("Повреждена карта абзацев Word.")


def _update_image_aspects(document: Document, media: dict[str, str], images: dict[str, bytes]) -> None:
    """Keep display width (cx) and rescale height (cy) if a replacement image changed ratio."""
    part = document.part
    for rel_id, rel_part in part.related_parts.items():
        partname = str(rel_part.partname).lstrip("/")
        key = media.get(partname)
        if not key or key not in images:
            continue
        try:
            img = DocxImage.from_blob(images[key])
            if img.width <= 0 or img.height <= 0:
                continue
        except Exception:
            continue
        target_ratio = img.height / img.width
        for blip in document.element.body.iter(_A + "blip"):
            if blip.get(_R + "embed") != rel_id:
                continue
            drawing = next(blip.iterancestors(qn("w:drawing")), None)
            if drawing is None:
                continue
            extent = drawing.find(".//" + _WP + "extent")
            if extent is None:
                continue
            try:
                cx = int(extent.get("cx", "0"))
                cy = int(extent.get("cy", "0"))
            except ValueError:
                continue
            if cx <= 0 or cy <= 0:
                continue
            new_cy = round(cx * target_ratio)
            if abs(new_cy - cy) / max(cy, 1) > 0.005:
                extent.set("cy", str(new_cy))
                sp = drawing.find(".//" + _PIC + "spPr/" + _A + "xfrm/" + _A + "ext")
                if sp is not None:
                    sp.set("cy", str(new_cy))


def _resolve_media_plan(
    index: LayoutIndex, images: dict[str, bytes],
) -> tuple[dict[str, str], set[str], set[str], bool]:
    """Resolve shared media parts across aliased ImageCells.

    Returns (effective_media, diverged_cells, format_mismatched_cells, fast_ok).
    """
    effective_media: dict[str, str] = {}
    diverged: set[str] = set()
    format_mismatched: set[str] = set()
    fast_ok = True
    for partname, fallback_key in index.media.items():
        owners = index.media_cells.get(partname) or [fallback_key]
        expected_sig = b"\x89PNG\r\n\x1a\n" if partname.lower().endswith(".png") else b"\xff\xd8\xff"
        valid: list[str] = []
        for cid in owners:
            if cid not in images:
                continue
            if images[cid].startswith(expected_sig):
                valid.append(cid)
            else:
                format_mismatched.add(cid)
        same_all = len(valid) == len(owners) and len({images[cid] for cid in valid}) == 1
        if not same_all:
            fast_ok = False
        chosen = fallback_key
        for cid in valid:
            if sha256(images[cid]).hexdigest() == index.image_hashes.get(cid):
                chosen = cid
                break
        else:
            if valid:
                chosen = valid[0]
        effective_media[partname] = chosen
        for cid in owners:
            if cid not in images:
                continue
            if cid not in valid or (chosen in images and images[cid] != images[chosen]):
                diverged.add(cid)
    return effective_media, diverged, format_mismatched, fast_ok


def _is_skipped_sect_p(node: etree._Element) -> bool:
    return (
        node.tag == qn("w:p")
        and bool(node.xpath("./w:pPr/w:sectPr"))
        and not node.xpath(".//w:t | .//m:oMath | .//w:br | .//w:drawing | .//w:tab | .//w:bookmarkStart")
    )


def _deduplicate_docpr_ids(body: etree._Element) -> None:
    seen: set[int] = set()
    next_id = 1
    for docpr in body.iter(_WP + "docPr"):
        raw = docpr.get("id")
        try:
            val = int(raw) if raw is not None else -1
        except ValueError:
            val = -1
        if val <= 0 or val in seen:
            while next_id in seen:
                next_id += 1
            docpr.set("id", str(next_id))
            seen.add(next_id)
            next_id += 1
        else:
            seen.add(val)


def _build_groups(
    document: Document,
    project: Project,
    bindings: list[Binding],
    eq_hashes: list[str],
    media: dict[str, str],
) -> list[CellGroup]:
    """Partition manifest cells and top-level w:body nodes into minimal CellGroups."""
    body = document.element.body
    body_nodes = [el for el in body if el.tag != qn("w:sectPr")]
    cells = project.manifest.cells
    if not cells or not body_nodes:
        return []

    # Map global slot -> cell_idx and global eq -> cell_idx
    slot_to_cell: list[int] = []
    eq_to_cell: list[int] = []
    captions: Counter = Counter()
    for ci, cell in enumerate(cells):
        c_vals, _, c_eqs, _, _ = _cell_payload(project, cell, captions)
        slot_to_cell.extend([ci] * len(c_vals))
        eq_to_cell.extend([ci] * c_eqs)

    # Map global w:p index -> top-level body node index
    p_to_node: dict[int, int] = {}
    p_counter = 0
    for ni, node in enumerate(body_nodes):
        for _ in node.iter(qn("w:p")):
            p_to_node[p_counter] = ni
            p_counter += 1

    # Map global m:oMath index -> (top-level body node index, local eq index in node)
    eq_in_node: dict[int, list[int]] = defaultdict(list)
    eq_counter = 0
    for ni, node in enumerate(body_nodes):
        for _ in node.iter(qn("m:oMath")):
            eq_in_node[ni].append(eq_counter)
            eq_counter += 1

    # Disjoint-set union over cells and nodes linked by bindings/tables/images/equations
    parent_c = list(range(len(cells)))

    def find(x: int) -> int:
        while parent_c[x] != x:
            parent_c[x] = parent_c[parent_c[x]]
            x = parent_c[x]
        return x

    def union(a: int, b: int) -> None:
        ra, rb = find(a), find(b)
        if ra != rb:
            lo, hi = (ra, rb) if ra < rb else (rb, ra)
            parent_c[hi] = lo

    node_cells: dict[int, set[int]] = defaultdict(set)
    node_bindings: dict[int, list[tuple[int, Binding]]] = defaultdict(list)

    for b in bindings:
        ni = p_to_node.get(b.paragraph)
        if ni is None:
            continue
        slots = [s for s in b.lines if s is not None] if b.lines else [b.slot]
        owners = {slot_to_cell[s] for s in slots if s < len(slot_to_cell)}
        if not owners:
            continue
        node_cells[ni].update(owners)
        # Convert global paragraph index to local index within body_nodes[ni]
        first_p_in_node = next(k for k, v in p_to_node.items() if v == ni)
        local_p = b.paragraph - first_p_in_node
        node_bindings[ni].append((local_p, b))

    for ni, eq_idxs in eq_in_node.items():
        for ei in eq_idxs:
            if ei < len(eq_to_cell):
                node_cells[ni].add(eq_to_cell[ei])

    # Match TableCells to w:tbl nodes in order
    tbl_cells = [ci for ci, c in enumerate(cells) if isinstance(c, TableCell)]
    tbl_nodes = [ni for ni, node in enumerate(body_nodes) if node.tag == qn("w:tbl")]
    if len(tbl_cells) == len(tbl_nodes):
        for ci, ni in zip(tbl_cells, tbl_nodes, strict=True):
            node_cells[ni].add(ci)

    # Match ImageCells to drawing nodes by relationship -> media -> cell.id
    part = document.part
    rid_to_key = {}
    for rid, rel_part in part.related_parts.items():
        partname = str(rel_part.partname).lstrip("/")
        if partname in media:
            rid_to_key[rid] = media[partname]
    cell_id_to_idx = {c.id: ci for ci, c in enumerate(cells)}
    img_by_sha: dict[str, deque[int]] = defaultdict(deque)
    for ci, c in enumerate(cells):
        if isinstance(c, ImageCell):
            img_by_sha[sha256(project.images[c.id]).hexdigest()].append(ci)
    for ni, node in enumerate(body_nodes):
        for blip in node.iter(_A + "blip"):
            key = rid_to_key.get(blip.get(_R + "embed"))
            if key and key in cell_id_to_idx:
                ci = cell_id_to_idx[key]
                if isinstance(cells[ci], ImageCell):
                    sha = sha256(project.images[key]).hexdigest()
                    if img_by_sha[sha]:
                        node_cells[ni].add(img_by_sha[sha].popleft())
                    else:
                        node_cells[ni].add(ci)

    # Assign remaining unmapped cells (empty TextCell / PageBreakCell) monotonically
    assigned_cells = {ci for owners in node_cells.values() for ci in owners}
    unmapped_nodes = [ni for ni in range(len(body_nodes)) if ni not in node_cells]
    empty_nodes = [
        ni for ni in unmapped_nodes
        if body_nodes[ni].tag == qn("w:p")
        and not _is_skipped_sect_p(body_nodes[ni])
        and not body_nodes[ni].xpath(
            ".//w:t | .//m:oMath | .//a:blip | .//w:br[@w:type='page' or @w:type='column']"
        )
    ]
    break_nodes: list[int] = []
    for ni, node in enumerate(body_nodes):
        if node.tag == qn("w:p"):
            cnt = len(node.xpath(
                ".//w:br[(@w:type='page' or @w:type='column') and not(ancestor::w:tc or ancestor::w:txbxContent)]"
            ))
            break_nodes.extend([ni] * cnt)

    cell_node_bounds: dict[int, tuple[int, int]] = {}
    for ni, owners in node_cells.items():
        for ci in owners:
            lo, hi = cell_node_bounds.get(ci, (ni, ni))
            cell_node_bounds[ci] = (min(lo, ni), max(hi, ni))

    used_empty: set[int] = set()
    used_break_slots: set[int] = set()
    for ci, cell in enumerate(cells):
        if ci in assigned_cells:
            continue
        lo = max((cell_node_bounds[k][1] for k in cell_node_bounds if k < ci), default=-1)
        hi = min((cell_node_bounds[k][0] for k in cell_node_bounds if k > ci), default=len(body_nodes))
        if isinstance(cell, PageBreakCell):
            picked = None
            for slot_i, ni in enumerate(break_nodes):
                if slot_i not in used_break_slots and lo <= ni <= hi:
                    picked = (slot_i, ni)
                    break
            if picked is not None:
                used_break_slots.add(picked[0])
                node_cells[picked[1]].add(ci)
                assigned_cells.add(ci)
                cell_node_bounds[ci] = (picked[1], picked[1])
        elif isinstance(cell, TextCell) and cell.content == "":
            picked_ni = None
            for ni in empty_nodes:
                if ni not in used_empty and lo < ni < hi:
                    picked_ni = ni
                    break
            if picked_ni is not None:
                used_empty.add(picked_ni)
                node_cells[picked_ni].add(ci)
                assigned_cells.add(ci)
                cell_node_bounds[ci] = (picked_ni, picked_ni)

    # Bail out cleanly to empty groups (exact fast-path only) if any cell could not be mapped
    if len(assigned_cells) != len(cells):
        return []

    # Union all cells sharing a node, and enforce contiguous cell intervals
    for ni, owners in node_cells.items():
        it = sorted(owners)
        for a, b in zip(it, it[1:]):
            union(a, b)

    # Also ensure every cell interval is contiguous
    changed = True
    while changed:
        changed = False
        by_root: dict[int, list[int]] = defaultdict(list)
        for ci in range(len(cells)):
            by_root[find(ci)].append(ci)
        for members in by_root.values():
            lo, hi = min(members), max(members)
            for ci in range(lo, hi + 1):
                if find(ci) != find(lo):
                    union(lo, ci)
                    changed = True

    # Build final ordered groups (ensure node lists are also disjoint across groups)
    for ni, owners in node_cells.items():
        roots = {find(ci) for ci in owners}
        root = min(roots)
        for r in roots:
            union(root, r)
    # Recompute cleanly after final unions
    final_cells: dict[int, list[int]] = defaultdict(list)
    final_nodes: dict[int, list[int]] = defaultdict(list)
    for ci in range(len(cells)):
        final_cells[find(ci)].append(ci)
    for ni, owners in sorted(node_cells.items()):
        final_nodes[find(min(owners))].append(ni)

    # Preserve any remaining unmapped non-skipped body nodes (e.g., decorative/empty paragraphs)
    # by attaching them to the nearest group in the same section before computing local bindings.
    node_section: list[int] = []
    sec_idx = 0
    for node in body_nodes:
        node_section.append(sec_idx)
        if node.tag == qn("w:p") and node.xpath("./w:pPr/w:sectPr"):
            sec_idx += 1
    mapped_all = {ni for nlist in final_nodes.values() for ni in nlist}
    ordered_roots = sorted(final_cells, key=lambda r: final_cells[r][0])
    group_range = {r: (min(final_nodes[r]), max(final_nodes[r])) for r in ordered_roots if final_nodes[r]}
    group_sec = {r: node_section[group_range[r][0]] for r in group_range}
    for ni, node in enumerate(body_nodes):
        if ni in mapped_all or _is_skipped_sect_p(node):
            continue
        sec = node_section[ni]
        same_sec = [r for r in ordered_roots if r in group_sec and group_sec[r] == sec]
        if not same_sec:
            continue
        preceding = [r for r in same_sec if group_range[r][0] <= ni]
        target_root = preceding[-1] if preceding else same_sec[0]
        final_nodes[target_root].append(ni)
        lo_n, hi_n = group_range[target_root]
        group_range[target_root] = (min(lo_n, ni), max(hi_n, ni))

    # Verify strict 1:1 non-overlap and contiguous node order
    used_nodes: set[int] = set()
    result: list[CellGroup] = []
    for root in sorted(final_cells, key=lambda r: final_cells[r][0]):
        c_idxs = sorted(final_cells[root])
        n_idxs = sorted(final_nodes[root])
        if c_idxs != list(range(c_idxs[0], c_idxs[-1] + 1)):
            return []
        if not n_idxs or (used_nodes & set(n_idxs)):
            return []
        used_nodes.update(n_idxs)
        c_ids = [cells[i].id for i in c_idxs]
        # Compute local slot base offset for this group
        local_slot_map: dict[int, int] = {}
        local_slot_counter = 0
        for ci in c_idxs:
            for s, owner in enumerate(slot_to_cell):
                if owner == ci:
                    local_slot_map[s] = local_slot_counter
                    local_slot_counter += 1
        # Collect local bindings (paragraph index relative to concatenated group nodes)
        local_bindings: list[Binding] = []
        p_offset = 0
        for ni in n_idxs:
            for local_p, b in sorted(node_bindings.get(ni, []), key=lambda x: x[0]):
                if b.lines:
                    mapped_lines = [local_slot_map[s] if s is not None else None for s in b.lines]
                    first_slot = next(s for s in mapped_lines if s is not None)
                    local_bindings.append(Binding(
                        paragraph=p_offset + local_p, slot=first_slot, lines=mapped_lines, runs=b.runs,
                    ))
                else:
                    local_bindings.append(Binding(
                        paragraph=p_offset + local_p, slot=local_slot_map[b.slot], runs=b.runs,
                    ))
            p_offset += sum(1 for _ in body_nodes[ni].iter(qn("w:p")))

        local_eqs: list[str] = []
        for ni in n_idxs:
            for ei in eq_in_node.get(ni, []):
                local_eqs.append(eq_hashes[ei])

        g_struct, g_roles = _cell_group_signature(project, c_ids)
        result.append(CellGroup(
            cells=c_ids,
            nodes=n_idxs,
            structure=g_struct,
            roles=g_roles,
            bindings=local_bindings,
            equations=local_eqs,
        ))

    return result


def _hydrate_bindings(
    paragraphs: list[etree._Element], bindings: list[Binding], values: list[str],
) -> bool:
    previous = -1
    used = set()
    for b in bindings:
        if b.paragraph <= previous or b.paragraph >= len(paragraphs) or b.slot >= len(values):
            return False
        previous = b.paragraph
        value = values[b.slot]
        if b.lines:
            slots = [slot for slot in b.lines if slot is not None]
            if not slots or slots[0] != b.slot or max(slots) >= len(values):
                return False
            separator = BLOCK_BREAK if b.runs.startswith("3,") else "\n"
            value = separator.join(values[slot] if slot is not None else "" for slot in b.lines)
            used.update(slots)
        if not fill_paragraph(paragraphs[b.paragraph], b.runs, value):
            return False
        used.add(b.slot)
    return len(used) == len(values)


@dataclass
class WordLayout:
    index: LayoutIndex
    parts: dict[str, bytes]

    @classmethod
    def capture(cls, document: Document, project: Project) -> WordLayout:
        """Strip ordinary body text, recording per-cell groups for hybrid editing."""
        from .word_parts import split_parts

        texts, digest = _content_v3_global(project)
        equations = _bind_equations(document, project)
        bindings = _match(document, texts)
        parts, media = split_parts(document, project.images)
        image_hashes = {cid: sha256(data).hexdigest() for cid, data in project.images.items()}
        by_sha: dict[str, list[str]] = defaultdict(list)
        for cid, digest_hex in image_hashes.items():
            by_sha[digest_hex].append(cid)
        media_cells = {
            partname: list(by_sha[image_hashes[primary_key]])
            for partname, primary_key in media.items()
            if primary_key in image_hashes
        }
        groups = _build_groups(document, project, bindings, equations, media)
        roles = _role_hashes(project)
        plan = _section_plan(project)
        sect_count = len(document.sections)
        sections = [
            SectionSnap(name=name, layout_hash=_page_layout_hash(project, name), sect_pr_index=idx)
            for idx, (_, name) in enumerate(plan)
            if idx < sect_count
        ]
        index = LayoutIndex(
            version=3,
            structure=digest,
            media=media,
            bindings=bindings,
            equations=equations,
            groups=groups,
            roles=roles,
            sections=sections,
            captions_hash=_captions_hash(project),
            media_cells=media_cells,
            image_hashes=image_hashes,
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
    def read(cls, root: Path) -> WordLayout:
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

    def _can_use_fast_path(self, project: Project, digest: str, *, media_fast_ok: bool = True) -> bool:
        if self.index.version < 3:
            return digest == self.index.structure
        if not media_fast_ok:
            return False
        if digest != self.index.structure:
            return False
        if self.index.captions_hash is not None and self.index.captions_hash != _captions_hash(project):
            return False
        current_roles = _role_hashes(project)
        for name, saved_hash in self.index.roles.items():
            if current_roles.get(name) != saved_hash:
                return False
        return True

    def validate(self, project: Project) -> None:
        """Lightweight validation without constructing a python-docx Document."""
        from .word_parts import validate_parts

        is_v3 = self.index.version >= 3
        allow_hybrid = is_v3 and bool(self.index.groups)
        if is_v3:
            effective_media, _, format_mismatched, media_fast_ok = _resolve_media_plan(
                self.index, project.images
            )
            check_images = (
                {k: v for k, v in project.images.items() if k not in format_mismatched}
                if allow_hybrid
                else project.images
            )
            validate_parts(self.parts, effective_media, check_images, allow_missing_media=allow_hybrid)
        else:
            media_fast_ok = True
            validate_parts(self.parts, self.index.media, project.images, allow_missing_media=False)

        # Validate binding stamps and strict monotonic indices upfront
        previous = -1
        for b in self.index.bindings:
            if b.paragraph <= previous:
                raise LmdError("Повреждена карта абзацев Word.")
            previous = b.paragraph
            _validate_binding_spec(b.runs)
        for g in self.index.groups:
            prev_p = -1
            for b in g.bindings:
                if b.paragraph <= prev_p:
                    raise LmdError("Повреждена карта абзацев Word.")
                prev_p = b.paragraph
                _validate_binding_spec(b.runs)

        if not is_v3:
            values, digest = _content(project, include_image_hashes=True)
            if digest != self.index.structure:
                raise LmdError(f"Изменились структура, разметка или изображения проекта. {_PORTABLE}")
            for b in self.index.bindings:
                if b.slot >= len(values) or (b.lines and max((s for s in b.lines if s is not None), default=0) >= len(values)):
                    raise LmdError("Повреждена карта абзацев Word.")
            if self.index.version == 2 and len(project.equations.order) != len(self.index.equations):
                raise LmdError(f"Изменилось количество формул Word. {_PORTABLE}")
            return

        values, digest = _content_v3_global(project)
        if self._can_use_fast_path(project, digest, media_fast_ok=media_fast_ok):
            for b in self.index.bindings:
                if b.slot >= len(values) or (b.lines and max((s for s in b.lines if s is not None), default=0) >= len(values)):
                    raise LmdError("Повреждена карта абзацев Word.")
            if len(project.equations.order) != len(self.index.equations):
                raise LmdError(f"Изменилось количество формул Word. {_PORTABLE}")
        elif not self.index.groups:
            raise LmdError(f"Изменились структура, разметка или изображения проекта. {_PORTABLE}")

    def _render_fast(self, project: Project, values: list[str]) -> Document:
        from .word_parts import join_parts

        document = join_parts(self.parts, self.index.media, project.images)
        if any(n.text for n in document.element.body.iter(qn("w:t"))):
            raise LmdError("Обнаружен текст в пустой разметке Word.")
        paragraphs = list(document.element.body.iter(qn("w:p")))
        if not _hydrate_bindings(paragraphs, self.index.bindings, values):
            raise LmdError(f"Нельзя сохранить разметку абзаца Word. {_PORTABLE}")
        if self.index.version >= 2:
            originals = list(document.element.body.iter(qn("m:oMath")))
            sources = project.equations.order
            if len(originals) != len(sources) or len(originals) != len(self.index.equations):
                raise LmdError(f"Изменилось количество формул Word. {_PORTABLE}")
            for original, source, eq_digest in zip(originals, sources, self.index.equations, strict=True):
                if _equation_hash(source) != eq_digest:
                    original.getparent().replace(original, project.equations.copy(source))
        if self.index.version >= 3:
            _update_image_aspects(document, self.index.media, project.images)
        return document

    def _render_hybrid(self, project: Project) -> Document:
        from docx.oxml import OxmlElement
        from docx.section import Section

        from .renderer.context import RenderContext
        from .renderer.engine import RENDERERS
        from .renderer.sections import configure_section
        from .word_parts import join_parts

        effective_media, diverged_cells, format_mismatched, _ = _resolve_media_plan(
            self.index, project.images
        )
        join_images = {k: v for k, v in project.images.items() if k not in format_mismatched}
        document = join_parts(self.parts, effective_media, join_images, allow_missing_media=True)
        _update_image_aspects(document, effective_media, join_images)
        body = document.element.body
        if any(n.text for n in body.iter(qn("w:t"))):
            raise LmdError("Обнаружен текст в пустой разметке Word.")

        cells = project.manifest.cells
        pages = project.layout.page_layouts
        active = (cells[0].page_layout if cells else None) or project.manifest.default_page_layout
        # Initialize RenderContext BEFORE detaching orig_nodes so next_bookmark
        # accounts for every w:bookmarkStart/@w:id already in preserved Word XML.
        ctx = RenderContext(document, project, pages[active])
        ctx.install_styles()

        # Extract all original section properties (intermediate + trailing) and detach body nodes.
        trailing_sect = body.find(qn("w:sectPr"))
        saved_sects: list[etree._Element] = []
        orig_nodes: list[etree._Element] = []
        for child in list(body):
            if child is trailing_sect:
                continue
            ppr = child.find(qn("w:pPr")) if child.tag == qn("w:p") else None
            if ppr is not None:
                sect = ppr.find(qn("w:sectPr"))
                if sect is not None:
                    saved_sects.append(deepcopy(sect))
                    ppr.remove(sect)
            body.remove(child)
            orig_nodes.append(child)
        if trailing_sect is not None:
            saved_sects.append(deepcopy(trailing_sect))

        # Index saved sections by (name, layout_hash) for O(1) reuse of untouched headers/footers.
        snap_by_key: dict[tuple[str, str], deque[etree._Element]] = defaultdict(deque)
        for snap in self.index.sections:
            if snap.sect_pr_index < len(saved_sects):
                snap_by_key[(snap.name, snap.layout_hash)].append(saved_sects[snap.sect_pr_index])

        # Index captured CellGroups by their ordered tuple of cell IDs.
        groups_by_cells: dict[tuple[str, ...], CellGroup] = {
            tuple(g.cells): g for g in self.index.groups
        }
        current_roles = _role_hashes(project)

        # Track equation source slices per cell in manifest order.
        cell_eq_sources: dict[str, list[str]] = {}
        eq_cursor = 0
        tmp_cap: Counter = Counter()
        for cell in project.manifest.cells:
            _, _, eq_cnt, _, _ = _cell_payload(project, cell, tmp_cap)
            cell_eq_sources[cell.id] = project.equations.order[eq_cursor : eq_cursor + eq_cnt]
            eq_cursor += eq_cnt

        def apply_section_break(sec_name: str, is_final: bool) -> None:
            key = (sec_name, _page_layout_hash(project, sec_name))
            saved_queue = snap_by_key.get(key)
            reused = bool(saved_queue)
            # For new/modified sections emit a clean w:sectPr with NO copied
            # headerReference/footerReference so configure_section never mutates shared headers.
            new_sect = deepcopy(saved_queue.popleft()) if reused else OxmlElement("w:sectPr")
            anchor = body.find(qn("w:sectPr"))
            if is_final:
                if anchor is None:
                    return
                body.replace(anchor, new_sect)
                if not reused:
                    configure_section(document.sections[-1], pages[sec_name], ctx.styles["body"])
                return
            prev = anchor.getprevious() if anchor is not None else None
            if (
                prev is not None
                and prev.tag == qn("w:p")
                and prev.find(f"{qn('w:pPr')}/{qn('w:sectPr')}") is None
            ):
                ppr = prev.find(qn("w:pPr"))
                if ppr is None:
                    ppr = OxmlElement("w:pPr")
                    prev.insert(0, ppr)
                ppr.insert_element_before(new_sect, "w:pPrChange")
            else:
                sep_p = OxmlElement("w:p")
                ppr = OxmlElement("w:pPr")
                ppr.append(new_sect)
                sep_p.append(ppr)
                anchor.addprevious(sep_p)
            if not reused:
                configure_section(Section(new_sect, document.part), pages[sec_name], ctx.styles["body"])

        # Pre-index single-cell and multi-cell group matches.
        max_group_len = max((len(g.cells) for g in self.index.groups), default=1)
        by_id = {c.id: c for c in cells}
        page_starts = {"new_page", "even_page", "odd_page"}

        ci = 0
        while ci < len(cells):
            cell = cells[ci]
            changed = False
            if ci > 0:
                changed = (cell.page_layout is not None and cell.page_layout != active) or cell.new_section
                if changed:
                    apply_section_break(active, is_final=False)
                    active = cell.page_layout or active
                    ctx.page = pages[active]
                    ctx.column = 0

            # Try matching the longest captured CellGroup starting at ci
            matched_group: CellGroup | None = None
            for length in range(min(max_group_len, len(cells) - ci), 0, -1):
                key = tuple(cells[j].id for j in range(ci, ci + length))
                cand = groups_by_cells.get(key)
                if cand is None:
                    continue
                g_struct, _ = _cell_group_signature(project, list(key))
                if g_struct != cand.structure:
                    continue
                if any(current_roles.get(r) != self.index.roles.get(r) for r in cand.roles):
                    continue
                if any(isinstance(by_id[cid], ImageCell) and (cid not in project.images or cid in diverged_cells) for cid in key):
                    continue
                matched_group = cand
                break

            if matched_group is not None:
                # Hydrate a deep copy of the original XML nodes with live text, captions, and equations.
                probe_counters = ctx.counters.copy()
                g_values: list[str] = []
                g_eqs: list[str] = []
                for cid in matched_group.cells:
                    c_vals, _, _, _, _ = _cell_payload(project, by_id[cid], probe_counters)
                    g_values.extend(c_vals)
                    g_eqs.extend(cell_eq_sources.get(cid, []))

                cloned = [deepcopy(orig_nodes[ni]) for ni in matched_group.nodes if ni < len(orig_nodes)]
                g_paras = [p for node in cloned for p in node.iter(qn("w:p"))]
                g_orig_eqs = [e for node in cloned for e in node.iter(qn("m:oMath"))]

                if (
                    len(g_orig_eqs) == len(g_eqs) == len(matched_group.equations)
                    and _hydrate_bindings(g_paras, matched_group.bindings, g_values)
                ):
                    for orig_e, src, eq_digest in zip(g_orig_eqs, g_eqs, matched_group.equations, strict=True):
                        if _equation_hash(src) != eq_digest:
                            orig_e.getparent().replace(orig_e, project.equations.copy(src))
                    anchor = body.find(qn("w:sectPr"))
                    for node in cloned:
                        anchor.addprevious(node)
                    ctx.counters = probe_counters
                    ci += len(matched_group.cells)
                    continue

            # Fallback: suppress redundant explicit page breaks adjacent to next-page section breaks.
            if cell.type == "page_break" and cell.kind == "page":
                if changed and ctx.page.start_type in page_starts:
                    ci += 1
                    continue
                next_cell = cells[ci + 1] if ci + 1 < len(cells) else None
                if next_cell is not None:
                    next_changed = (
                        (next_cell.page_layout is not None and next_cell.page_layout != active)
                        or next_cell.new_section
                    )
                    next_layout = next_cell.page_layout or active
                    if next_changed and pages[next_layout].start_type in page_starts:
                        ci += 1
                        continue

            RENDERERS[cell.type](ctx, cell)
            ci += 1

        apply_section_break(active, is_final=True)
        _deduplicate_docpr_ids(body)
        return document

    def render(self, project: Project) -> Document:
        is_v3 = self.index.version >= 3
        values, digest = _content_v3_global(project) if is_v3 else _content(project, include_image_hashes=True)
        media_fast_ok = _resolve_media_plan(self.index, project.images)[3] if is_v3 else True
        if self._can_use_fast_path(project, digest, media_fast_ok=media_fast_ok):
            return self._render_fast(project, values)
        if not is_v3 or not self.index.groups:
            raise LmdError(f"Изменились структура, разметка или изображения проекта. {_PORTABLE}")
        return self._render_hybrid(project)
