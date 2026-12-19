"""Manifest schema. Discriminated unions keep errors local to the offending cell."""

from datetime import date as Date, datetime
from typing import Annotated, Any, Literal, Self

from pydantic import AliasChoices, Field, field_validator, model_validator

from .layout import Name, Schema, Side, Version
from .table import TableData


class Metadata(Schema):
    title: str = Field(default="", max_length=255)
    author: str = Field(default="", max_length=255)
    subject: str = Field(default="", max_length=255)
    keywords: str = Field(default="", max_length=255)
    description: str = Field(default="", max_length=255)
    language: str = Field(default="", max_length=255)
    date: Date | Annotated[str, Field(max_length=255)] | None = None

    @field_validator("date")
    @classmethod
    def check_date(cls, value: Date | str | None) -> Date | str | None:
        if isinstance(value, str) and value:
            try:
                datetime.fromisoformat(value)
            except ValueError as exc:
                raise ValueError("Дата должна быть в формате ISO 8601, например 2026-03-31") from exc
        return value


class Cell(Schema):
    id: Name
    page_layout: Name | None = None
    new_section: bool = False
    role: Name | None = None


class NumberingRef(Schema):
    id: Name
    level: int = Field(default=1, ge=1, le=9)


class TextCell(Cell):
    type: Literal["text"]
    source: Name | None = None
    content: str | None = None
    block_roles: list[Name | None] = Field(default_factory=list)
    bookmarks: list[Annotated[str, Field(pattern=r"^\w{1,40}$")]] = Field(default_factory=list)
    numbering: NumberingRef | None = None

    @model_validator(mode="after")
    def check_content(self) -> Self:
        if (self.source is None) == (self.content is None):
            raise ValueError(f"{self.id}: укажите ровно одно поле source или content")
        return self


class FormulaCell(Cell):
    type: Literal["formula"]
    source: Name | None = None
    latex: Name | None = Field(default=None, validation_alias=AliasChoices("latex", "content"))
    align: Side | None = None

    @model_validator(mode="after")
    def check_source(self) -> Self:
        if (self.source is None) == (self.latex is None):
            raise ValueError(f"{self.id}: укажите ровно одно поле source или latex")
        return self


class ImageCell(Cell):
    type: Literal["image"]
    source: Name
    alt_text: str | None = None
    caption: str | None = None
    width_cm: float | None = Field(default=None, gt=0)
    width_percent: float | None = Field(default=None, gt=0, le=100)
    align: Side | None = None

    @model_validator(mode="after")
    def check_width(self) -> Self:
        if self.width_cm is not None and self.width_percent is not None:
            raise ValueError(f"{self.id}: выберите width_cm или width_percent")
        return self


class TableCell(Cell):
    type: Literal["table"]
    source: Name | None = None
    data: TableData | None = Field(
        default=None, validation_alias=AliasChoices("data", "table", "content")
    )
    caption: str | None = None
    repeat_header: bool = True

    @model_validator(mode="before")
    @classmethod
    def collect_inline_fields(cls, value: Any) -> Any:
        if isinstance(value, dict) and "rows" in value and "data" not in value:
            fields = set(TableData.model_fields) | {"column_alignments"}
            value = dict(value)
            value["data"] = {field: value.pop(field) for field in fields if field in value}
        return value

    @model_validator(mode="after")
    def check_data(self) -> Self:
        if (self.source is None) == (self.data is None):
            raise ValueError(f"{self.id}: задайте таблицу через source или data")
        return self


class PageBreakCell(Cell):
    type: Literal["page_break"]
    kind: Literal["page", "column"] = "page"


DocumentCell = Annotated[
    TextCell | FormulaCell | TableCell | ImageCell | PageBreakCell, Field(discriminator="type")
]


class Manifest(Schema):
    schema_version: Version
    meta: Metadata = Field(default_factory=Metadata)
    layout: Name = "./layout.yaml"
    word_layout: bool = False
    math: bool = True
    default_page_layout: Name = "default"
    cells: list[DocumentCell]

    @model_validator(mode="after")
    def unique_ids(self) -> Self:
        seen = set()
        bookmarks = set()
        for cell in self.cells:
            if cell.id in seen:
                raise ValueError(f"Повторяющийся id ячейки: {cell.id!r}")
            seen.add(cell.id)
            if isinstance(cell, TextCell):
                for name in cell.bookmarks:
                    if name in bookmarks:
                        raise ValueError(f"Повторяющаяся закладка: {name!r}")
                    bookmarks.add(name)
        return self
