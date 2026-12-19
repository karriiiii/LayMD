"""Read the physical Word table grid without duplicating merged cells."""

import re
from pathlib import Path

from docx.oxml.ns import qn
from docx.enum.table import WD_ROW_HEIGHT_RULE
from docx.shared import Twips
from docx.table import Table, _Cell
from docx.text.paragraph import Paragraph

from ..models.table import MAX_COLUMNS, TableData, TableEntry
from .paragraphs import paragraph_events
from .styles import Styles

_ALIGN = {"start": "left", "left": "left", "center": "center", "end": "right", "right": "right"}
_HEIGHT_RULES = {
    WD_ROW_HEIGHT_RULE.AUTO: "auto",
    WD_ROW_HEIGHT_RULE.AT_LEAST: "at_least",
    WD_ROW_HEIGHT_RULE.EXACTLY: "exact",
}
_EDGES = {qn(f"w:{name}"): edge for name, edge in (
    ("top", "top"), ("left", "left"), ("start", "left"),
    ("bottom", "bottom"), ("right", "right"), ("end", "right"),
)}
_HEX_COLOR = re.compile(r"^[a-fA-F0-9]{6}$")


def _valid_color(raw: str | None) -> str | None:
    if not raw:
        return None
    if raw == "auto":
        return "auto"
    cleaned = raw.lstrip("#")
    if _HEX_COLOR.fullmatch(cleaned):
        return cleaned.upper()
    return None


def _warn(warnings: list[str], message: str) -> None:
    if message not in warnings:
        warnings.append(message)


def _cell_text(cell: _Cell, warnings: list[str], root: Path | None) -> str:
    lines = []
    for block in cell.iter_inner_content():
        if isinstance(block, Paragraph):
            if block._p.xpath(".//m:oMath"):
                events = paragraph_events(block, warnings, root=root, plain=True)
                lines.append("".join(value for kind, value in events if kind == "text"))
            else:
                lines.append(block.text.replace("$", r"\$"))
        else:
            _warn(warnings, "Вложенные таблицы преобразованы в текст с табуляцией.")
            for row in block.rows:
                texts = (_cell_text(_Cell(tc, block), warnings, root) for tc in row._tr.tc_lst)
                lines.append("\t".join(texts))
    return "\n".join(lines)


def _hidden_borders(cell: _Cell) -> list[str]:
    return [
        _EDGES[node.tag] for node in cell._tc.xpath("./w:tcPr/w:tcBorders/*")
        if node.tag in _EDGES and node.get(qn("w:val")) in ("nil", "none")
    ]


def _grid_properties(table: Table, warnings: list[str]) -> dict:
    # A table style such as Table Grid can supply borders even without direct tblBorders.
    sources = [table._tbl]
    style = table.style
    seen = set()
    while style is not None and style.style_id not in seen:
        seen.add(style.style_id)
        sources.append(style.element)
        style = style.base_style
    settings = {"border_width_pt": 0}
    for source in sources:
        values = source.xpath('./w:tblPr/w:tblInd[@w:type="dxa"]/@w:w')
        if values:
            try:
                settings["indent_cm"] = round(Twips(int(values[0])).cm, 5)
                break
            except ValueError:
                continue
    for source in sources:
        borders = source.xpath("./w:tblPr/w:tblBorders/*")
        if not borders:
            continue
        visible = [b for b in borders if b.get(qn("w:val")) not in ("none", "nil")]
        if visible:
            first = visible[0]
            try:
                sz = int(first.get(qn("w:sz"), "4"))
            except ValueError:
                sz = 4
            settings["border_width_pt"] = min(12, sz / 8)
            settings["border_color_hex"] = _valid_color(first.get(qn("w:color"))) or "auto"
            keys = (qn("w:val"), qn("w:sz"), qn("w:color"))
            if (first.get(qn("w:val")) != "single" or
                    len({tuple(edge.get(k) for k in keys) for edge in borders}) > 1):
                _warn(warnings, "Границы таблицы заменены одинаковыми сплошными линиями.")
        break
    return settings


def _entry(cell: _Cell, warnings: list[str], styles: Styles | None, root: Path | None) -> TableEntry:
    paragraphs = cell.paragraphs
    role = None
    if styles and paragraphs:
        semantic, override = styles.paragraph(paragraphs[0])
        role = override or semantic
        if role in ("body", "table_header", "table_cell"):
            role = None
    aligns = [p._p.xpath("string(./w:pPr/w:jc/@w:val)") for p in paragraphs]
    align = aligns[0] if aligns else ""
    if len(set(aligns)) > 1:
        _warn(warnings, "Для всех абзацев ячейки использовано выравнивание первого абзаца.")
    vertical = cell.vertical_alignment
    fill = cell._tc.xpath("./w:tcPr/w:shd/@w:fill")
    entry = TableEntry(
        text=_cell_text(cell, warnings, root),
        role=role,
        hidden_borders=_hidden_borders(cell),
        colspan=cell._tc.grid_span,
        align="justify" if align == "both" else _ALIGN.get(align),
        vertical_align=(vertical.name.lower() if vertical is not None and vertical.name != "BOTH"
                        else "top"),
        background_hex=_valid_color(fill[0]) if fill else None,
    )
    runs = [run for paragraph in paragraphs for run in paragraph.runs if run.text.strip()]
    for name in ("bold", "italic", "underline"):
        values = {getattr(run, name) for run in runs}
        if len(values) > 1:
            _warn(warnings, "Смешанное начертание текста внутри ячейки упрощено.")
        elif values and None not in values:
            setattr(entry, name, bool(values.pop()))
    return entry


def _widths(table: Table, count: int, warnings: list[str]) -> dict:
    widths = []
    for w in table._tbl.xpath("./w:tblGrid/w:gridCol/@w:w"):
        try:
            widths.append(int(w))
        except ValueError:
            widths = []
            break
    if len(widths) != count or min(widths) <= 0 or len(set(widths)) == 1:
        # python-docx can set individual tcW values while leaving an equal-width grid.
        for row in table.rows:
            cells = row._tr.tc_lst
            if len(cells) == count and all(tc.width and tc.width > 0 for tc in cells):
                preferred = [tc.width.twips for tc in cells]
                if len(widths) != count or min(widths) <= 0 or len(set(preferred)) > 1:
                    widths = preferred
                break
    result = {}
    if len(widths) == count and min(widths) > 0:
        total = sum(widths)
        percents = [round(100 * w / total, 6) for w in widths]
        percents[-1] = round(100 - sum(percents[:-1]), 6)
        result.update(col_widths_percent=percents, width_cm=round(Twips(total).cm, 5))
    else:
        _warn(warnings, "Ширины столбцов не указаны, применено равномерное распределение.")
    if preferred_nodes := table._tbl.xpath("./w:tblPr/w:tblW"):
        preferred = preferred_nodes[0]
        kind = preferred.get(qn("w:type"))
        raw = preferred.get(qn("w:w"), "0")
        try:
            if kind == "pct":
                percent = float(raw[:-1]) if raw.endswith("%") else float(raw) / 50
                if percent > 0:
                    result.pop("width_cm", None)
                    result["width_percent"] = min(100.0, percent)
            elif kind == "dxa" and int(raw) > 0:
                result["width_cm"] = round(Twips(int(raw)).cm, 5)
        except ValueError:
            pass
    return result


def read_table(
    table: Table, warnings: list[str], styles: Styles | None = None, *, root: Path | None = None,
) -> tuple[TableData, bool]:
    """Convert each physical row once, tracking open vertical spans by grid column."""
    count = len(table._tbl.xpath("./w:tblGrid/w:gridCol"))
    if not count and table.rows:
        count = max(sum(tc.grid_span for tc in row._tr.tc_lst) for row in table.rows)
    if not table.rows or not 1 <= count <= MAX_COLUMNS:
        raise ValueError("Таблица пуста или число её столбцов не поддерживается Word")
    rows = []
    heights = []
    rules = []
    header_count = 0
    repeat = False
    previous = {}
    for i, row in enumerate(table.rows):
        heights.append(row.height.pt if row.height is not None else None)
        rules.append(_HEIGHT_RULES.get(row.height_rule))
        flags = row._tr.xpath("./w:trPr/w:tblHeader")
        repeated = bool(flags) and flags[0].get(qn("w:val")) not in ("0", "false", "off")
        before = row._tr.xpath("./w:trPr/w:gridBefore/@w:val")
        col = int(before[0]) if before else 0
        if not 0 <= col <= count:
            raise ValueError("Недопустимый отступ строки таблицы")
        entries = [TableEntry(text="") for _ in range(col)]
        current = {}
        styled = []
        for tc in row._tr.tc_lst:
            cell = _Cell(tc, table)
            if tc.vMerge == "continue" and col in previous:
                parent = previous[col]
                if tc.grid_span != parent.colspan:
                    raise ValueError("Разная ширина строк в вертикально объединённой ячейке")
                parent.rowspan += 1
                for edge in _hidden_borders(cell):
                    if edge != "top" and edge not in parent.hidden_borders:
                        parent.hidden_borders.append(edge)
                if extra := _cell_text(cell, warnings, root).strip():
                    parent.text = f"{parent.text}\n{extra}"
                current[col] = parent
            else:
                entry = _entry(cell, warnings, styles, root)
                entries.append(entry)
                if header_count == i and not repeated:
                    styled.extend(
                        getattr(p.style, "name", None) == "LMD table_header" for p in cell.paragraphs
                    )
                if tc.vMerge == "restart":
                    current[col] = entry
            col += tc.grid_span
        if col > count:
            raise ValueError("Строка выходит за пределы сетки таблицы")
        entries.extend(TableEntry(text="") for _ in range(count - col))
        continuation = not entries and i > 0 and not repeat
        if header_count == i and (repeated or continuation or (styled and all(styled))):
            header_count += 1
            repeat |= repeated
        rows.append(entries)
        previous = current

    # Word allows vertical spans to cross a header boundary. Preserve the merge.
    if any(i + e.rowspan > header_count for i, row in enumerate(rows[:header_count]) for e in row):
        _warn(warnings, "Шапка пересекает объединённые ячейки и включена в данные таблицы.")
        header_count, repeat = 0, False
    for row in rows[:header_count]:
        for entry in row:
            if entry.background_hex is None:
                entry.background_hex = "auto"
    if table._tbl.xpath(".//w:drawing | .//w:pict"):
        _warn(warnings, "Изображения внутри ячеек таблицы пропущены.")
    if table._tbl.xpath(".//w:hyperlink"):
        _warn(warnings, "Для ссылок в ячейках таблицы сохранён только видимый текст.")
    align = table._tbl.xpath("string(./w:tblPr/w:jc/@w:val)")
    return TableData(
        headers=rows[:header_count],
        rows=rows[header_count:],
        row_heights_pt=heights if any(value is not None for value in heights) else None,
        row_height_rules=rules if any(rules) else None,
        align=_ALIGN.get(align, "left"),
        **_grid_properties(table, warnings),
        **_widths(table, count, warnings),
    ), repeat
