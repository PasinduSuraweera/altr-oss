"""Pydantic specs for the three document types.

These models serve double duty: they validate what the model sends, and their
JSON schemas become the tool-call parameter schemas the model sees. Keep the
field descriptions model-facing - they are effectively prompt text.
"""

from __future__ import annotations

import re
from typing import Annotated, Literal, Union

from pydantic import (
    AfterValidator,
    BaseModel,
    BeforeValidator,
    ConfigDict,
    Field,
    model_validator,
)

from .formats import normalize_number_format
from .repair import number_from_text
from .theme import normalize_hex

ChartType = Literal["bar", "line", "pie"]

HexColor = Annotated[str, AfterValidator(normalize_hex)]
NumberFormat = Annotated[str, AfterValidator(normalize_number_format)]

_FORMAT_DESC = "Excel number format, e.g. '$#,##0', '0.0%', 'yyyy-mm-dd'."


def _own_fields_first(schema: dict, cls: type[BaseModel]) -> None:
    """List a model's own fields before the ones it shares with others, so the
    JSON schema shows the model 'op' or 'filename' first."""
    shared = {
        name
        for base in cls.__mro__[1:]
        if issubclass(base, BaseModel)
        for name in base.model_fields
    }
    properties = schema["properties"]
    schema["properties"] = {
        name: properties[name] for name in sorted(properties, key=shared.__contains__)
    }


class _SharedFields(BaseModel):
    model_config = ConfigDict(json_schema_extra=_own_fields_first)


class TextStyle(_SharedFields):
    """Character formatting; omitted fields are left as they are."""

    bold: bool | None = None
    italic: bool | None = None
    color: HexColor | None = Field(None, description="Hex, e.g. '#C00000'.")
    size: float | None = Field(None, ge=6, le=96, description="Font size in points.")

# --- Word documents (.docx) -------------------------------------------------


class Heading(BaseModel):
    type: Literal["heading"] = "heading"
    level: int = Field(1, ge=1, le=9, description="1 is the largest heading.")
    text: str


class Paragraph(BaseModel):
    type: Literal["paragraph"] = "paragraph"
    text: str = Field(
        description="Supports inline markdown: **bold**, *italic*, `code`."
    )


class ListItem(BaseModel):
    text: str
    level: int = Field(0, ge=0, le=8, description="Indent level; 0 is top level.")
    numbered: bool | None = Field(
        None, description="Set only to differ from the list's own type."
    )


_ITEMS_DESC = "Plain strings, or {text, level} objects for nested items."


class BulletList(BaseModel):
    type: Literal["bullet_list"] = "bullet_list"
    items: list[str | ListItem] = Field(min_length=1, description=_ITEMS_DESC)


class NumberedList(BaseModel):
    type: Literal["numbered_list"] = "numbered_list"
    items: list[str | ListItem] = Field(min_length=1, description=_ITEMS_DESC)
    start: int = Field(1, ge=0, description="Number of the first item.")


class Quote(BaseModel):
    type: Literal["quote"] = "quote"
    text: str = Field(description="Block quotation; newlines separate paragraphs.")


class Table(BaseModel):
    type: Literal["table"] = "table"
    headers: list[str] = Field(min_length=1)
    rows: list[list[str]] = Field(
        default_factory=list,
        description="Each row must have the same number of cells as headers.",
    )


class Image(BaseModel):
    type: Literal["image"] = "image"
    path: str = Field(
        description="Path to an existing local image file (.png/.jpg). Only "
        "reference files the user explicitly told you about."
    )
    width_inches: float | None = Field(None, gt=0, le=10)
    caption: str | None = None


class Markdown(BaseModel):
    type: Literal["markdown"] = "markdown"
    text: str = Field(
        description="Markdown converted to document content. Supports #-headings, "
        "nested -/1. lists, > quotes, | pipe tables |, paragraphs, and inline "
        "**bold**/*italic*/`code`."
    )


class PageBreak(BaseModel):
    type: Literal["page_break"] = "page_break"


Block = Annotated[
    Union[
        Heading,
        Paragraph,
        BulletList,
        NumberedList,
        Quote,
        Table,
        Image,
        Markdown,
        PageBreak,
    ],
    Field(discriminator="type"),
]


_PAGE_PLACEHOLDER = r"(?:[XYN#]|\{[^{}]*\}|\[[^\[\]]*\]|<[^<>]*>)"
_TYPED_PAGE_NUMBER = re.compile(
    rf"\bpage\s+{_PAGE_PLACEHOLDER}(?!\w)(?:\s*(?:of|/)\s*{_PAGE_PLACEHOLDER}(?!\w))?",
    re.IGNORECASE,
)


class PageSetup(_SharedFields):
    """Content repeated on every page."""

    header: str | None = Field(None, description="Text at the top of every page.")
    footer: str | None = Field(None, description="Text at the bottom of every page.")
    page_numbers: bool | None = Field(None, description="Show 'Page X of Y' in the footer.")
    watermark: str | None = Field(
        None, description="Large faint text behind every page, e.g. 'DRAFT'."
    )

    @model_validator(mode="after")
    def _use_real_page_numbers(self):
        """Turn a typed-out 'Page X of Y' into page numbers that work."""
        if self.footer and (match := _TYPED_PAGE_NUMBER.search(self.footer)):
            self.footer = (
                self.footer[: match.start()] + self.footer[match.end() :]
            ).strip(" |-\t")
            if self.page_numbers is None:
                self.page_numbers = True
        return self


class DocumentSpec(PageSetup):
    """A Word document composed of ordered content blocks."""

    filename: str = Field(description="Output file name, e.g. 'report.docx'.")
    title: str | None = Field(None, description="Optional document title heading.")
    blocks: list[Block] = Field(min_length=1, description="Document content, in order.")


# --- Spreadsheets (.xlsx) ---------------------------------------------------

# Text cells holding a plain number become numbers, or formulas would skip them.
Cell = Annotated[Union[str, int, float, bool, None], BeforeValidator(number_from_text)]


class Column(BaseModel):
    header: str

    @model_validator(mode="before")
    @classmethod
    def _find_header(cls, data):
        """Accept "Cost" and {"name": "Cost"} for {"header": "Cost"}."""
        if isinstance(data, str):
            return {"header": data}
        if isinstance(data, dict) and "header" not in data:
            names = (data.get(key) for key in ("name", "title", "text"))
            return {**data, "header": next((n for n in names if n), "")}
        return data

    width: float | None = Field(None, gt=0, description="Column width in characters.")
    number_format: NumberFormat | None = Field(None, description=_FORMAT_DESC)


class ChartAxes(_SharedFields):
    """Axis options shared by sheet and slide charts; pie charts have no axes."""

    x_title: str | None = Field(None, description="Category axis title.")
    y_title: str | None = Field(None, description="Value axis title, e.g. 'USD'.")
    number_format: NumberFormat | None = Field(
        None, description="Value axis number format, e.g. '$#,##0'."
    )


class SheetChart(ChartAxes):
    """A chart embedded in a worksheet, built from the sheet's own data."""

    kind: ChartType = "bar"
    title: str
    label_column: int = Field(
        1, ge=1, description="1-based index of the column holding category labels."
    )
    value_columns: list[int] = Field(
        default_factory=list,
        description="1-based indexes of numeric columns to plot as series. "
        "Leave empty to plot every numeric column.",
    )


class Sheet(BaseModel):
    name: str = Field(max_length=31, description="Worksheet tab name.")
    columns: list[Column] = Field(
        default_factory=list, description="Header row; rendered bold."
    )
    rows: list[list[Cell]] = Field(
        min_length=1,
        description="Data rows. String cells starting with '=' are Excel formulas, "
        "e.g. '=SUM(B2:B10)'.",
    )
    freeze_header: bool = Field(True, description="Keep the header row visible on scroll.")
    charts: list[SheetChart] = Field(
        default_factory=list,
        description="Charts plotting this sheet's data, placed beside it.",
    )

    @model_validator(mode="after")
    def _drop_repeated_header(self) -> "Sheet":
        """Models often repeat the column names as the first row of data."""
        headers = [column.header.strip().lower() for column in self.columns]
        if any(headers) and self.rows:
            first = [str(cell or "").strip().lower() for cell in self.rows[0]]
            if first == headers:
                self.rows = self.rows[1:]
        return self


class SpreadsheetSpec(BaseModel):
    """An Excel workbook with one or more worksheets."""

    filename: str = Field(description="Output file name, e.g. 'budget.xlsx'.")
    sheets: list[Sheet] = Field(min_length=1)


# --- Presentations (.pptx) --------------------------------------------------


class BulletPoint(BaseModel):
    text: str
    level: int = Field(0, ge=0, le=4, description="Indent level; 0 is top level.")


class ChartSeries(BaseModel):
    name: str
    values: list[float] = Field(min_length=1)


class SlideChart(ChartAxes):
    """A chart drawn on a slide from inline data."""

    kind: ChartType = "bar"
    categories: list[str] = Field(min_length=1)
    series: list[ChartSeries] = Field(
        min_length=1,
        description="Each series must have exactly one value per category.",
    )


class SlideImage(BaseModel):
    path: str = Field(
        description="Path to an existing local image file (.png/.jpg). Only "
        "reference files the user explicitly told you about."
    )


class Slide(BaseModel):
    layout: Literal["title", "bullets", "section", "chart", "image"] = Field(
        "bullets",
        description="'title' for the opening slide, 'section' for a divider, "
        "'bullets' for a regular content slide, 'chart' for a chart slide, "
        "'image' for a full-width image slide.",
    )
    title: str
    subtitle: str | None = Field(None, description="Only used by title/section layouts.")
    bullets: list[str | BulletPoint] = Field(
        default_factory=list,
        description="Body content for the 'bullets' layout: plain strings, or "
        "{text, level} objects for indented bullets.",
    )
    chart: SlideChart | None = Field(None, description="Required for the 'chart' layout.")
    image: SlideImage | None = Field(None, description="Required for the 'image' layout.")
    notes: str | None = Field(None, description="Speaker notes for this slide.")

    @model_validator(mode="before")
    @classmethod
    def _find_title(cls, data):
        """Models often title the chart instead of the slide it is on."""
        if isinstance(data, dict) and not data.get("title"):
            chart = data.get("chart")
            title = chart.get("title") if isinstance(chart, dict) else None
            return {**data, "title": title or ""}
        return data

    @model_validator(mode="after")
    def _check_layout_content(self) -> "Slide":
        self.bullets = [
            b if isinstance(b, BulletPoint) else BulletPoint(text=b)
            for b in self.bullets
        ]
        if self.layout == "chart" and self.chart is None:
            raise ValueError("a 'chart' slide needs the 'chart' field")
        if self.layout == "image" and self.image is None:
            raise ValueError("an 'image' slide needs the 'image' field")
        return self


class PresentationSpec(BaseModel):
    """A PowerPoint deck built from a list of slides."""

    filename: str = Field(description="Output file name, e.g. 'pitch.pptx'.")
    slides: list[Slide] = Field(min_length=1)


# --- Reading and editing existing files --------------------------------------

_PATH_DESC = (
    "Path to an existing file the user told you about, e.g. 'output/report.docx'."
)


class ReadFileSpec(BaseModel):
    """Inspect an existing .docx/.xlsx/.pptx before editing it."""

    path: str = Field(description=_PATH_DESC)


class AppendBlocks(BaseModel):
    """Add new content blocks at the end of the document."""

    op: Literal["append_blocks"] = "append_blocks"
    blocks: list[Block] = Field(min_length=1)


class InsertBlocks(BaseModel):
    """Add new content blocks next to an existing paragraph."""

    op: Literal["insert_blocks"] = "insert_blocks"
    index: int = Field(ge=0, description="Paragraph index from read_office_file.")
    position: Literal["before", "after"] = "after"
    blocks: list[Block] = Field(min_length=1)


class ReplaceText(BaseModel):
    """Replace every occurrence of a phrase throughout the document."""

    op: Literal["replace_text"] = "replace_text"
    find: str = Field(min_length=1)
    replace: str


class SetParagraph(BaseModel):
    """Rewrite one paragraph, keeping its style."""

    op: Literal["set_paragraph"] = "set_paragraph"
    index: int = Field(ge=0, description="Paragraph index from read_office_file.")
    text: str


class DeleteParagraph(BaseModel):
    op: Literal["delete_paragraph"] = "delete_paragraph"
    index: int = Field(ge=0, description="Paragraph index from read_office_file.")


class StyleParagraph(TextStyle):
    """Restyle one paragraph without changing its text."""

    op: Literal["style_paragraph"] = "style_paragraph"
    index: int = Field(ge=0, description="Paragraph index from read_office_file.")
    style: str | None = Field(
        None, description="Named Word style, e.g. 'Heading 2', 'Normal', 'Quote'."
    )
    align: Literal["left", "center", "right", "justify"] | None = None


class TableCell(BaseModel):
    row: int = Field(ge=0, description="0 is the header row.")
    column: int = Field(ge=0, description="0 is the first column.")
    text: str


class EditTable(BaseModel):
    """Change an existing table. Row numbers refer to the table as read."""

    op: Literal["edit_table"] = "edit_table"
    table: int = Field(ge=0, description="Table index from read_office_file.")
    set_cells: list[TableCell] = Field(default_factory=list)
    delete_rows: list[int] = Field(default_factory=list)
    add_rows: list[list[str]] = Field(default_factory=list)
    add_before_row: int | None = Field(
        None, ge=0, description="Where add_rows go; omit to add at the bottom."
    )

    @model_validator(mode="after")
    def _check_has_work(self) -> "EditTable":
        if not (self.set_cells or self.delete_rows or self.add_rows):
            raise ValueError("edit_table needs set_cells, delete_rows, or add_rows")
        return self


class SetPageSetup(PageSetup):
    """Set the header, footer, page numbers, or watermark. Omitted fields stay
    as they are; an empty string removes that element."""

    op: Literal["set_page_setup"] = "set_page_setup"


DocEdit = Annotated[
    Union[
        AppendBlocks,
        InsertBlocks,
        ReplaceText,
        SetParagraph,
        StyleParagraph,
        DeleteParagraph,
        EditTable,
        SetPageSetup,
    ],
    Field(discriminator="op"),
]


class EditDocumentSpec(BaseModel):
    """Edits to an existing Word document. Every index refers to the file as
    read, so earlier edits in the same call never shift later ones."""

    path: str = Field(description=_PATH_DESC)
    edits: list[DocEdit] = Field(min_length=1)


class SetCells(BaseModel):
    """Write values into individual cells by A1-style reference."""

    op: Literal["set_cells"] = "set_cells"
    sheet: str = Field(
        "", description="Worksheet name; may be left out if there is only one."
    )
    cells: dict[str, Cell] = Field(
        min_length=1,
        description="A1-style refs to values, e.g. {\"B2\": 120, \"C7\": \"=SUM(C2:C6)\"}.",
    )


class AppendRows(BaseModel):
    """Add data rows after the last used row of a worksheet."""

    op: Literal["append_rows"] = "append_rows"
    sheet: str = Field(
        "", description="Worksheet name; may be left out if there is only one."
    )
    rows: list[list[Cell]] = Field(min_length=1)


class InsertRows(BaseModel):
    """Insert data rows above an existing row, e.g. above a Total row. The
    total's formula and charts grow to include them, so leave those alone."""

    op: Literal["insert_rows"] = "insert_rows"
    sheet: str = Field(
        "", description="Worksheet name; may be left out if there is only one."
    )
    before_row: int = Field(ge=1, description="1-based Excel row number.")
    rows: list[list[Cell]] = Field(min_length=1)


class DeleteRows(BaseModel):
    """Delete rows. Formulas and charts are adjusted to follow."""

    op: Literal["delete_rows"] = "delete_rows"
    sheet: str = Field(
        "", description="Worksheet name; may be left out if there is only one."
    )
    first_row: int = Field(ge=1, description="1-based Excel row number.")
    count: int = Field(1, ge=1)


class FormatCells(TextStyle):
    """Restyle a range of cells without changing its values."""

    op: Literal["format_cells"] = "format_cells"
    sheet: str = Field(
        "", description="Worksheet name; may be left out if there is only one."
    )
    range: str = Field(description="A1-style range, e.g. 'B2:B20', 'C:C', or 'A1'.")
    fill: HexColor | None = Field(None, description="Background color, hex.")
    number_format: NumberFormat | None = Field(None, description=_FORMAT_DESC)


class AddChart(BaseModel):
    """Add a chart of a worksheet's existing data."""

    op: Literal["add_chart"] = "add_chart"
    sheet: str = Field(
        "", description="Worksheet name; may be left out if there is only one."
    )
    chart: SheetChart


class AddSheet(BaseModel):
    """Add a whole new worksheet to the workbook."""

    op: Literal["add_sheet"] = "add_sheet"
    sheet: Sheet


SheetEdit = Annotated[
    Union[
        SetCells, AppendRows, InsertRows, DeleteRows, FormatCells, AddChart, AddSheet
    ],
    Field(discriminator="op"),
]


class EditSpreadsheetSpec(BaseModel):
    """Edits applied in order to an existing Excel workbook. Inserting or
    deleting rows shifts the row numbers later edits must use."""

    path: str = Field(description=_PATH_DESC)
    edits: list[SheetEdit] = Field(min_length=1)


class AppendSlides(BaseModel):
    """Add new slides at the end of the deck."""

    op: Literal["append_slides"] = "append_slides"
    slides: list[Slide] = Field(min_length=1)


class InsertSlides(BaseModel):
    """Add new slides before an existing slide."""

    op: Literal["insert_slides"] = "insert_slides"
    before: int = Field(ge=0, description="Slide index from read_office_file.")
    slides: list[Slide] = Field(min_length=1)


class DeleteSlide(BaseModel):
    op: Literal["delete_slide"] = "delete_slide"
    index: int = Field(ge=0, description="Slide index from read_office_file.")


class SetBullets(BaseModel):
    """Replace the bullets of one slide, keeping its look."""

    op: Literal["set_bullets"] = "set_bullets"
    index: int = Field(ge=0, description="Slide index from read_office_file.")
    bullets: list[str | BulletPoint] = Field(min_length=1)


class StyleSlideText(TextStyle):
    """Restyle a slide's title or body text."""

    op: Literal["style_text"] = "style_text"
    index: int = Field(ge=0, description="Slide index from read_office_file.")
    target: Literal["title", "body"] = "body"


class SetSlideTitle(BaseModel):
    op: Literal["set_slide_title"] = "set_slide_title"
    index: int = Field(ge=0, description="Slide index from read_office_file.")
    title: str


class ReplaceSlideText(BaseModel):
    """Replace every occurrence of a phrase across all slides."""

    op: Literal["replace_text"] = "replace_text"
    find: str = Field(min_length=1)
    replace: str


SlideEdit = Annotated[
    Union[
        AppendSlides,
        InsertSlides,
        DeleteSlide,
        SetSlideTitle,
        SetBullets,
        StyleSlideText,
        ReplaceSlideText,
    ],
    Field(discriminator="op"),
]


class EditPresentationSpec(BaseModel):
    """Edits to an existing PowerPoint deck. Every index refers to the file as
    read, so earlier edits in the same call never shift later ones."""

    path: str = Field(description=_PATH_DESC)
    edits: list[SlideEdit] = Field(min_length=1)
