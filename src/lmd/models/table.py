"""Structured tables. Spanned positions are omitted from the input rows."""

from __future__ import annotations

from math import isclose
from typing import Annotated, Any, Literal, Self

from pydantic import (
    AliasChoices,
    BaseModel,
    ConfigDict,
    Field,
    StringConstraints,
    field_validator,
    model_validator,
)

Alignment = Literal["left", "center", "right", "justify"]
TableAlignment = Literal["left", "center", "right"]
VerticalAlignment = Literal["top", "center", "bottom"]
Percent = Annotated[float, Field(gt=0, le=100)]
Color = Annotated[str, Field(pattern=r"^(auto|#?[a-fA-F0-9]{6})$")]
Border = Literal["top", "left", "bottom", "right"]
RowHeight = Annotated[float, Field(ge=0)]
HeightRule = Literal["auto", "at_least", "exact"]
MAX_COLUMNS = 63  # Word limit for a single table.


class TableEntry(BaseModel):
    model_config = ConfigDict(extra="forbid", strict=True, allow_inf_nan=False)

    text: str | int | float | bool | None
    colspan: int = Field(default=1, ge=1)
    rowspan: int = Field(default=1, ge=1)
    role: Annotated[str, StringConstraints(strip_whitespace=True, min_length=1)] | None = None
    align: Alignment | None = None
    vertical_align: VerticalAlignment = "center"
    background_hex: Color | None = None
    hidden_borders: list[Border] = Field(default_factory=list)
    bold: bool | None = None
    italic: bool | None = None
    underline: bool | None = None

    @model_validator(mode="before")
    @classmethod
    def expand_scalar(cls, value: Any) -> Any:
        if value is None or isinstance(value, (str, int, float, bool)):
            return {"text": value}
        return value


class TableData(BaseModel):
    model_config = ConfigDict(extra="forbid", strict=True, allow_inf_nan=False)

    headers: list[list[TableEntry]] = Field(default_factory=list)
    rows: list[list[TableEntry]]
    align: TableAlignment = "center"
    indent_cm: float = 0
    border_width_pt: float = Field(default=0.5, ge=0, le=12)
    border_color_hex: Color = "000000"
    width_cm: float | None = Field(default=None, gt=0)
    width_percent: Percent | None = None
    col_widths_percent: list[Percent] | None = None
    row_heights_pt: list[RowHeight | None] | None = None
    row_height_rules: list[HeightRule | None] | None = None
    col_aligns: list[Alignment] | None = Field(
        default=None, validation_alias=AliasChoices("col_aligns", "column_alignments")
    )

    @field_validator("headers", mode="before")
    @classmethod
    def expand_header(cls, value: Any) -> Any:
        if isinstance(value, list) and value and not isinstance(value[0], list):
            return [value]
        return value

    @property
    def column_count(self) -> int:
        return sum(entry.colspan for entry in (self.headers or self.rows)[0])

    @model_validator(mode="after")
    def validate_grid(self) -> Self:
        if not self.headers and not self.rows:
            raise ValueError("Укажите хотя бы одну строку в rows или headers")
        if self.width_cm is not None and self.width_percent is not None:
            raise ValueError("Выберите width_cm или width_percent")
        height = len(self.headers) + len(self.rows)
        if self.row_heights_pt is not None and len(self.row_heights_pt) != height:
            raise ValueError(f"row_heights_pt должен содержать {height} значений с учётом шапки")
        if self.row_height_rules is not None and len(self.row_height_rules) != height:
            raise ValueError(f"row_height_rules должен содержать {height} значений с учётом шапки")
        count = self.column_count
        if not 1 <= count <= MAX_COLUMNS:
            raise ValueError(f"Таблица Word должна содержать от 1 до {MAX_COLUMNS} столбцов")
        if self.col_widths_percent is not None:
            if len(self.col_widths_percent) != count:
                raise ValueError(f"col_widths_percent должен содержать {count} значений")
            if not isclose(sum(self.col_widths_percent), 100, abs_tol=1e-6):
                raise ValueError("Сумма col_widths_percent должна быть равна 100")
        if self.col_aligns is not None and len(self.col_aligns) != count:
            raise ValueError(f"col_aligns должен содержать {count} значений")
        self.placements()
        return self

    def placements(self) -> list[tuple[int, int, TableEntry]]:
        """Locate each entry's top-left corner, ensuring a complete rectangular grid."""
        count = self.column_count
        result = []
        for group, rows, offset in (
            ("headers", self.headers, 0),
            ("rows", self.rows, len(self.headers)),
        ):
            # Each column stores the first row free after an earlier rowspan.
            free_at = [0] * count
            for row_idx, row in enumerate(rows):
                col = 0
                for index, entry in enumerate(row):
                    while col < count and free_at[col] > row_idx:
                        col += 1
                    where = f"{group}[{row_idx}][{index}]"
                    end = col + entry.colspan
                    if end > count:
                        raise ValueError(f"{where} выходит за пределы {count} столбцов")
                    if row_idx + entry.rowspan > len(rows):
                        raise ValueError(f"{where} rowspan выходит за пределы {group}")
                    if any(r > row_idx for r in free_at[col:end]):
                        raise ValueError(f"{where} colspan пересекает другую ячейку")
                    free_at[col:end] = [row_idx + entry.rowspan] * entry.colspan
                    result.append((offset + row_idx, col, entry))
                    col = end
                if any(r <= row_idx for r in free_at):
                    raise ValueError(f"{group}[{row_idx}] заполняет не все {count} столбцов")
        return result
