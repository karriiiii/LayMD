"""Portable layout rules and physical page geometry, in millimetres."""

from copy import deepcopy
from string import Formatter
from typing import Annotated, Any, Literal, Self

from pydantic import BaseModel, ConfigDict, Field, StringConstraints, field_validator, model_validator

from .table import Alignment

Name = Annotated[str, StringConstraints(strip_whitespace=True, min_length=1)]
Version = Annotated[int, Field(ge=1, le=1)]
Side = Literal["left", "center", "right"]
NonNegative = Annotated[float, Field(ge=0)]
PAPER_MM = {
    "A4": (210, 297),
    "A3": (297, 420),
    "Letter": (215.9, 279.4),
    "Legal": (215.9, 355.6),
}
NumberFormat = Literal[
    "decimal", "upperRoman", "lowerRoman", "upperLetter", "lowerLetter", "decimalZero"
]
ROLES = ("body", "h1", "h2", "h3", "code", "quote", "table_header", "table_cell", "caption")


def deep_merge(base: dict, override: dict) -> dict:
    """Merge mappings recursively. Lists, scalars and explicit null replace the base."""
    merged = deepcopy(base)
    for key, value in override.items():
        if isinstance(value, dict) and isinstance(merged.get(key), dict):
            merged[key] = deep_merge(merged[key], value)
        else:
            merged[key] = deepcopy(value)
    return merged


class Schema(BaseModel):
    model_config = ConfigDict(strict=True, extra="forbid", allow_inf_nan=False)


class Margins(Schema):
    top: NonNegative = 20
    bottom: NonNegative = 20
    left: NonNegative = 30
    right: NonNegative = 15


class PageNumber(Schema):
    show: bool = True
    align: Side = "center"
    position: Literal["top", "bottom"] = "bottom"
    start_at: int | None = Field(default=None, ge=0)
    format: NumberFormat = "decimal"
    text_offset: int | None = Field(default=None, ge=0)


class PageColumn(Schema):
    width_mm: float = Field(gt=0)
    gap_mm: NonNegative | None = None


class PageColumns(Schema):
    count: int = Field(default=1, ge=1)
    gap_mm: NonNegative = 12.7
    separator: bool = False
    items: list[PageColumn] = Field(default_factory=list)

    @model_validator(mode="after")
    def check_count(self) -> Self:
        if self.items:
            if "count" not in self.model_fields_set:
                self.count = len(self.items)
            if self.count != len(self.items):
                raise ValueError("Число columns.items должно совпадать с columns.count")
        return self


class PageLayout(Schema):
    size: Literal["A4", "A3", "Letter", "Legal", "custom"] = "A4"
    width_mm: float | None = Field(default=None, gt=0)
    height_mm: float | None = Field(default=None, gt=0)
    orientation: Literal["portrait", "landscape"] = "portrait"
    start_type: Literal[
        "new_page", "continuous", "new_column", "even_page", "odd_page"
    ] = "new_page"
    margins_mm: Margins = Field(default_factory=Margins)
    gutter_mm: NonNegative = 0
    columns: PageColumns = Field(default_factory=PageColumns)
    page_number: PageNumber = Field(default_factory=PageNumber)
    header_distance_mm: NonNegative = 12.7
    footer_distance_mm: NonNegative = 12.7
    header_text: str = ""
    footer_text: str = ""
    header_align: Side = "left"
    footer_align: Side = "left"

    @property
    def dimensions_mm(self) -> tuple[float, float]:
        # For a custom sheet these are the actual, already oriented dimensions.
        if self.size == "custom":
            if self.width_mm is None or self.height_mm is None:
                raise ValueError("Для size: custom нужны width_mm и height_mm")
            return self.width_mm, self.height_mm
        width, height = PAPER_MM[self.size]
        return (height, width) if self.orientation == "landscape" else (width, height)

    @property
    def usable_width_mm(self) -> float:
        return self.dimensions_mm[0] - self.margins_mm.left - self.margins_mm.right - self.gutter_mm

    @property
    def usable_height_mm(self) -> float:
        return self.dimensions_mm[1] - self.margins_mm.top - self.margins_mm.bottom

    def width_for_column_mm(self, index: int) -> float:
        columns = self.columns
        if columns.items:
            return columns.items[index % columns.count].width_mm
        return (self.usable_width_mm - columns.gap_mm * (columns.count - 1)) / columns.count

    @property
    def column_width_mm(self) -> float:
        return self.width_for_column_mm(0)

    @model_validator(mode="after")
    def check_margins(self) -> Self:
        if self.size != "custom" and (self.width_mm is not None or self.height_mm is not None):
            raise ValueError("Поля width_mm и height_mm применяются только при size: custom")
        number = self.page_number
        text = self.header_text if number.position == "top" else self.footer_text
        if number.text_offset is not None and number.text_offset > len(text):
            raise ValueError("page_number.text_offset выходит за пределы текста колонтитула")
        if self.usable_width_mm <= 0 or self.usable_height_mm <= 0:
            raise ValueError("Поля margins_mm не оставляют места для содержимого")
        if self.column_width_mm <= 0:
            raise ValueError("Промежутки columns.gap_mm не оставляют места для колонок")
        return self


class TabStop(Schema):
    position_cm: float
    align: Literal["left", "center", "right", "decimal", "bar", "num", "list", "start", "end"] = "left"
    leader: Literal["spaces", "dots", "dashes", "lines", "heavy", "middle_dot"] = "spaces"


class BlockRule(Schema):
    font: Name = "Times New Roman"
    size_pt: float = Field(default=14, ge=1, le=1638)
    bold: bool = False
    italic: bool = False
    underline: bool = False
    strike: bool = False
    small_caps: bool = False
    uppercase: bool = False
    color_hex: str = Field(default="000000", pattern=r"^#?[a-fA-F0-9]{6}$")
    align: Alignment = "left"
    line_spacing: float = Field(default=1.0, gt=0)
    line_spacing_rule: Literal["multiple", "exact", "at_least"] = "multiple"
    left_indent_cm: float = 0
    right_indent_cm: float = 0
    first_line_indent_cm: float = 0
    tab_stops: list[TabStop] = Field(default_factory=list)
    character_spacing_pt: float = 0
    space_before_pt: NonNegative = 0
    space_after_pt: NonNegative = 0
    page_break_before: bool = False
    keep_with_next: bool = False
    keep_together: bool = False
    widow_control: bool | None = None
    outline_level: int | None = Field(default=None, ge=1, le=9)


class Caption(Schema):
    template: str
    position: Literal["above", "below"]

    @field_validator("template")
    @classmethod
    def check_placeholders(cls, template: str) -> str:
        for _, key, spec, conversion in Formatter().parse(template):
            if key is not None and (key not in ("title", "index") or spec or conversion):
                raise ValueError("Допустимы только подстановки {index} и {title}")
        return template


class Captions(Schema):
    figure: Caption = Caption(template="Рисунок {index} – {title}", position="below")
    table: Caption = Caption(template="Таблица {index} – {title}", position="above")


class NumberingLevel(Schema):
    format: NumberFormat | Literal["bullet"] = "decimal"
    template: str = Field(min_length=1, max_length=255)
    start: int = Field(default=1, ge=0)
    suffix: Literal["space", "tab", "nothing"] = "space"


class Layout(Schema):
    """Fully resolved rules. The loader consumes extends before validation."""

    schema_version: Version
    page_layouts: dict[Name, PageLayout] = Field(min_length=1)
    block_rules: dict[Name, BlockRule] = Field(default_factory=dict)
    numbering: dict[Name, Annotated[list[NumberingLevel], Field(min_length=1, max_length=9)]] = Field(default_factory=dict)
    captions: Captions = Field(default_factory=Captions)

    @field_validator("block_rules", mode="before")
    @classmethod
    def inherit_body(cls, rules: Any) -> Any:
        if isinstance(rules, dict) and isinstance(body := rules.get("body", {}), dict):
            return {
                name: {**body, **rule} if isinstance(rule, dict) else rule
                for name, rule in rules.items()
            }
        return rules

    @model_validator(mode="after")
    def supply_roles(self) -> Self:
        body = self.block_rules.setdefault("body", BlockRule())
        for role in ROLES:
            self.block_rules.setdefault(role, body.model_copy())
        return self
