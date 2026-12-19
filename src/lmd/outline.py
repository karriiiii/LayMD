"""Compact structural map of an LMD project for humans and LLM agents."""

from __future__ import annotations

import re
from pathlib import Path
from typing import Any

from .loader.resolver import Project, load_project
from .models.manifest import FormulaCell, ImageCell, PageBreakCell, TableCell, TextCell


def _snippet(text: str, limit: int = 72) -> str:
    clean = re.sub(r"\s+", " ", text).strip()
    if not clean:
        return "(пусто)"
    if len(clean) <= limit:
        return clean
    return clean[: limit - 1].rstrip() + "…"


def outline_data(project: Project) -> dict[str, Any]:
    """Return structured metadata and per-cell previews without loading full bodies."""
    items: list[dict[str, Any]] = []
    total_chars = 0
    for idx, cell in enumerate(project.manifest.cells, 1):
        entry: dict[str, Any] = {
            "index": idx,
            "id": cell.id,
            "type": cell.type,
        }
        if cell.page_layout:
            entry["page_layout"] = cell.page_layout
        if cell.new_section:
            entry["new_section"] = True
        if cell.role:
            entry["role"] = cell.role

        if isinstance(cell, TextCell):
            if cell.source:
                entry["source"] = cell.source
            if cell.bookmarks:
                entry["bookmarks"] = list(cell.bookmarks)
            text = project.texts.get(cell.id, "")
            total_chars += len(text)
            entry["preview"] = _snippet(text)
        elif isinstance(cell, FormulaCell):
            if cell.source:
                entry["source"] = cell.source
            latex = project.texts.get(cell.id, "")
            total_chars += len(latex)
            entry["preview"] = _snippet(latex)
        elif isinstance(cell, TableCell):
            if cell.source:
                entry["source"] = cell.source
            tbl = project.tables[cell.id]
            entry["rows"] = len(tbl.headers) + len(tbl.rows)
            entry["cols"] = tbl.column_count
            if cell.caption:
                entry["caption"] = cell.caption
            entry["preview"] = f"{entry['rows']}×{entry['cols']}" + (
                f" | {_snippet(cell.caption, 56)}" if cell.caption else ""
            )
        elif isinstance(cell, ImageCell):
            entry["source"] = cell.source
            if cell.caption:
                entry["caption"] = cell.caption
            entry["preview"] = _snippet(cell.caption, 60) if cell.caption else cell.source
        elif isinstance(cell, PageBreakCell):
            entry["kind"] = cell.kind
            entry["preview"] = cell.kind

        items.append(entry)

    return {
        "title": project.manifest.meta.title,
        "mode": "word_layout" if project.manifest.word_layout else "portable",
        "math": project.manifest.math,
        "cell_count": len(items),
        "page_layouts": len(project.layout.page_layouts),
        "block_rules": len(project.layout.block_rules),
        "total_chars": total_chars,
        "cells": items,
    }


def format_outline(project: Project) -> str:
    """Format a terse, token-efficient text table of the project structure."""
    data = outline_data(project)
    header = (
        f"Проект: {data['title'] or '(без названия)'} | режим: {data['mode']} | "
        f"ячеек: {data['cell_count']} | зон: {data['page_layouts']} | "
        f"стилей: {data['block_rules']} | символов: {data['total_chars']}"
    )
    lines = [header, "-" * min(len(header), 100)]
    for item in data["cells"]:
        tags = []
        if item.get("page_layout"):
            tags.append(f"page={item['page_layout']}")
        elif item.get("new_section"):
            tags.append("new_section")
        if item.get("role"):
            tags.append(f"role={item['role']}")
        if item.get("bookmarks"):
            tags.append(f"bm={','.join(item['bookmarks'])}")
        src = item.get("source") or "inline"
        meta = f" [{' '.join(tags)}]" if tags else ""
        lines.append(
            f"{item['index']:>3} | {item['id']:<16} | {item['type']:<10} | {src:<24}{meta} | {item['preview']}"
        )
    return "\n".join(lines)


def outline(project: Path | str | Project) -> dict[str, Any]:
    """Load (if needed) and return a structured project outline dictionary."""
    loaded = project if isinstance(project, Project) else load_project(project)
    return outline_data(loaded)
