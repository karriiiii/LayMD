"""Resolve Word's document defaults, style chains and paragraph overrides."""

import re
from copy import deepcopy

from docx.document import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_LINE_SPACING, WD_TAB_ALIGNMENT
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.oxml.ns import nsmap
from docx.shared import Cm, Length
from docx.styles.style import ParagraphStyle
from docx.text.paragraph import Paragraph
from lxml import etree

from ..models.layout import BlockRule


def _theme_fonts(document: Document) -> dict[str, str]:
    fonts = {}
    try:
        part = document.part.part_related_by(RT.THEME)
        root = etree.fromstring(part.blob, parser=etree.XMLParser(resolve_entities=False))
    except (KeyError, etree.XMLSyntaxError):
        return fonts
    for name in ("major", "minor"):
        latin = root.find(f".//a:fontScheme/a:{name}Font/a:latin", nsmap)
        if latin is not None and latin.get("typeface"):
            fonts[name] = latin.get("typeface")
    return fonts


def _defaults(document: Document) -> ParagraphStyle:
    # Use the same python-docx unit conversions for docDefaults and ordinary styles.
    element = OxmlElement("w:style")
    for prop in ("pPr", "rPr"):
        nodes = document.styles.element.xpath(f"./w:docDefaults/w:{prop}Default/w:{prop}")
        if nodes:
            element.append(deepcopy(nodes[0]))
    return ParagraphStyle(element)


def _cm(length: Length) -> float:
    for places in range(5):
        value = round(length.cm, places)
        if Cm(value).twips == length.twips:
            return value
    return length.cm


def _paragraph_settings(item: Paragraph | ParagraphStyle, inherited: dict) -> dict:
    fmt = item.paragraph_format
    settings = {}
    if fmt.alignment is not None:
        align = fmt.alignment.name.lower()
        settings["align"] = align if align in ("left", "right", "center") else "justify"
    for field in ("keep_with_next", "keep_together", "widow_control", "page_break_before"):
        if (value := getattr(fmt, field)) is not None:
            settings[field] = value
    for field in ("left_indent", "right_indent", "first_line_indent"):
        if (length := getattr(fmt, field)) is not None:
            settings[f"{field}_cm"] = _cm(length)
    if item._element.xpath("./w:pPr/w:tabs/w:tab"):
        stops = {t["position_cm"]: t for t in inherited.get("tab_stops", [])}
        for tab in fmt.tab_stops:
            pos = _cm(tab.position)
            if tab.alignment == WD_TAB_ALIGNMENT.CLEAR:
                stops.pop(pos, None)
            else:
                stops[pos] = {"position_cm": pos, "align": tab.alignment.name.lower(),
                              "leader": tab.leader.name.lower()}
        settings["tab_stops"] = [stops[key] for key in sorted(stops)]
    for field in ("space_before", "space_after"):
        if (length := getattr(fmt, field)) is not None:
            settings[f"{field}_pt"] = length.pt
    spacing = fmt.line_spacing
    if spacing is not None and spacing > 0:
        if isinstance(spacing, Length):
            least = fmt.line_spacing_rule == WD_LINE_SPACING.AT_LEAST
            settings.update(line_spacing=spacing.pt, line_spacing_rule="at_least" if least else "exact")
        else:
            settings.update(line_spacing=spacing, line_spacing_rule="multiple")
    outline = item._element.xpath("./w:pPr/w:outlineLvl/@w:val")
    if outline:
        level = int(outline[0])
        settings["outline_level"] = level + 1 if 0 <= level < 9 else None
    return settings


def _style_settings(style: ParagraphStyle, theme: dict[str, str], inherited: dict) -> dict:
    values = _paragraph_settings(style, inherited)
    if spacing := style.element.xpath("./w:rPr/w:spacing/@w:val"):
        values["character_spacing_pt"] = int(spacing[0]) / 20
    font = style.font
    for field in ("bold", "italic", "small_caps", "strike", "underline", "all_caps"):
        if (value := getattr(font, field)) is not None:
            values["uppercase" if field == "all_caps" else field] = bool(value)
    if font.name:
        values["font"] = font.name
    else:
        ref = style.element.xpath("string(./w:rPr/w:rFonts/@w:asciiTheme)")
        if ref[:5] in theme:
            values["font"] = theme[ref[:5]]
    if font.size:
        values["size_pt"] = max(1, font.size.pt)
    if font.color.rgb is not None:
        values["color_hex"] = str(font.color.rgb)
    return values


def _role(name: str, settings: dict) -> str:
    if name.startswith("LMD "):
        return name[4:].strip() or "body"
    heading = re.fullmatch(r"(?:heading|заголовок)\s*([1-6])", name, flags=re.I)
    if heading:
        return f"h{heading[1]}"
    if 1 <= (level := settings.get("outline_level") or 0) <= 6:
        return f"h{level}"
    if name.lower() in {"caption", "название", "подпись"}:
        return "caption"
    if name.lower() in {"quote", "intense quote", "цитата", "выделенная цитата"}:
        return "quote"
    if name.lower() in {"code", "код", "source code", "preformatted text"}:
        return "code"
    return "body"


class Styles:
    """Store shared paragraph formats once and leave semantic markup in Markdown."""

    def __init__(self, document: Document, warnings: list[str], *, simplify: bool = False):
        self.warnings = warnings
        self.simplify = simplify
        self.theme = _theme_fonts(document)
        self.defaults = {"font": "Calibri", "size_pt": 11,
                         **_style_settings(_defaults(document), self.theme, {})}
        self.cached: dict[str, dict] = {}
        self.rules: dict[str, dict] = {}
        self.variants: dict[tuple[str, str], str] = {}
        self.next_index: dict[str, int] = {}
        styles = document.styles
        normal = styles.default(WD_STYLE_TYPE.PARAGRAPH)
        self.rules["body"] = self.resolve(styles["LMD body"] if "LMD body" in styles else normal)
        for style in styles:
            if style.type == WD_STYLE_TYPE.PARAGRAPH and style.name and style.name.startswith("LMD "):
                self.rules[_role(style.name, {})] = self.resolve(style)
        self.rules.setdefault("code", {**self.rules["body"], "font": "Consolas"})

    def resolve(self, style: ParagraphStyle | None) -> dict:
        chain = []
        seen = set()
        while style is not None and style.style_id not in self.cached:
            if style.style_id in seen:
                self.warnings.append("Обнаружен цикл родительских стилей Word.")
                style = None
                break
            chain.append(style)
            seen.add(style.style_id)
            style = style.base_style
        result = self.defaults if style is None else self.cached[style.style_id]
        for item in reversed(chain):
            result = {**result, **_style_settings(item, self.theme, result)}
            self.cached[item.style_id] = result
        return result

    def paragraph(self, paragraph: Paragraph, *, is_list: bool = False) -> tuple[str, str | None]:
        style = paragraph.style
        name = (style.name if style is not None else "") or ""
        inherited = self.resolve(style)
        settings = {**inherited, **_paragraph_settings(paragraph, inherited)}
        role = _role(name, settings)
        semantic = role
        if role not in ("body", "quote", "code", "caption") and name.startswith("LMD "):
            if 1 <= (level := settings.get("outline_level") or 0) <= 6:
                semantic = f"h{level}"
            elif variant := re.fullmatch(r"(code|quote|caption)_\d+", role):
                semantic = variant[1]
        if is_list and not re.fullmatch(r"h[1-6]", semantic):
            # The list renderer supplies hanging indents according to nesting depth.
            for key in ("first_line_indent_cm", "left_indent_cm"):
                settings[key] = self.rules["body"].get(key, 0)
            semantic = role = "body"
        runs = [run for run in paragraph.runs if run.text.strip()]
        if not runs:
            runs = [run for link in paragraph.hyperlinks for run in link.runs if run.text.strip()]
        if not runs and (size := paragraph._p.xpath("./w:pPr/w:rPr/w:sz/@w:val")):
            # An empty line's height depends on the paragraph mark's font size.
            settings["size_pt"] = max(1, int(size[0]) / 2)
        if runs:
            spacing = {run._r.xpath("string(./w:rPr/w:spacing/@w:val)") for run in runs}
            if len(spacing) == 1 and "" not in spacing:
                settings["character_spacing_pt"] = int(spacing.pop()) / 20
            elif len(spacing) > 1:
                self.warnings.append("Разные межсимвольные интервалы в абзаце заменены интервалом стиля.")
            for mark in ("bold", "italic", "strike", "underline"):
                if settings.get(mark) and all(getattr(r.font, mark) is False for r in runs):
                    settings[mark] = False
            for key, values in (
                ("font", {run.font.name for run in runs}),
                ("size_pt", {run.font.size.pt if run.font.size else None for run in runs}),
                ("color_hex", {str(run.font.color.rgb) if run.font.color.rgb else None for run in runs}),
                ("uppercase", {run.font.all_caps for run in runs}),
                ("small_caps", {run.font.small_caps for run in runs}),
            ):
                if len(values) == 1 and None not in values:
                    settings[key] = values.pop()
                elif len(values) > 1:
                    self.warnings.append("Разные шрифты, цвета или кегли внутри абзаца упрощены.")
        if self.simplify:
            for key in ("left_indent_cm", "right_indent_cm", "first_line_indent_cm"):
                if key in settings and settings[key] is not None:
                    q = round(settings[key] * 20) / 20  # 0.05 cm grid
                    settings[key] = 0.0 if abs(q) < 0.05 else q
            for key in ("space_before_pt", "space_after_pt"):
                if key in settings and settings[key] is not None:
                    q = round(settings[key] * 2) / 2  # 0.5 pt grid
                    settings[key] = 0.0 if abs(q) < 0.5 else q
            if "character_spacing_pt" in settings and settings["character_spacing_pt"] is not None:
                if abs(settings["character_spacing_pt"]) <= 0.15:
                    settings["character_spacing_pt"] = 0.0
            if settings.get("tab_stops"):
                # Drop decorative micro tab stops unless they have visible leaders (e.g., TOC dots).
                kept = [
                    {**t, "position_cm": round(t["position_cm"] * 4) / 4}
                    for t in settings["tab_stops"]
                    if t.get("leader", "spaces") != "spaces"
                ]
                settings["tab_stops"] = kept
        # Fill defaults before comparison. An explicit zero can cancel inherited formatting.
        rule = BlockRule.model_validate(settings)
        settings = rule.model_dump()
        base = self.rules.setdefault(role, settings)
        if settings == BlockRule.model_validate(base).model_dump():
            if role in ("body", "quote", "code") or re.fullmatch(r"h[1-6]", role):
                return role, None
            return semantic, role
        stem = role
        if role == "body" and name not in ("Normal", "LMD body", "") and not is_list:
            stem = "word_" + (re.sub(r"\W+", "_", name.lower()).strip("_") or "style")
        key = (stem, rule.model_dump_json())
        if key in self.variants:
            return semantic, self.variants[key]
        index = self.next_index.get(stem, 1 if stem != role else 2)
        while True:
            candidate = stem if index == 1 else f"{stem}_{index}"
            if self.rules.setdefault(candidate, settings) == settings:
                self.variants[key] = candidate
                self.next_index[stem] = index + 1
                return semantic, candidate
            index += 1

    def export(self) -> dict:
        """The v1 loader fills omitted properties from body, so only store differences."""
        body = BlockRule.model_validate(self.rules["body"]).model_dump()
        result = {"body": {"font": body["font"], "size_pt": body["size_pt"],
                           **BlockRule.model_validate(body).model_dump(exclude_defaults=True)}}
        for name, values in self.rules.items():
            if name == "body":
                continue
            rule = BlockRule.model_validate(values).model_dump()
            result[name] = {key: value for key, value in rule.items() if value != body[key]}
        return result
