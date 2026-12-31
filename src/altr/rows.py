"""Insert and delete worksheet rows, keeping everything that refers to them.

openpyxl moves the cells but leaves formulas, merged ranges, tables,
conditional formats, and so on pointing at the old rows. This module moves
those too, following the rules Excel uses, with one addition: a range that
ends right above the inserted rows grows to include them when it feeds a
total below, so inserting above a Total row keeps the total right.
"""

from __future__ import annotations

import copy
import re
from collections.abc import Callable

from openpyxl import Workbook
from openpyxl.formatting.formatting import ConditionalFormattingList
from openpyxl.formula import Tokenizer
from openpyxl.formula.tokenizer import Token, TokenizerError
from openpyxl.utils import get_column_letter, range_boundaries
from openpyxl.worksheet.cell_range import MultiCellRange
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.worksheet.worksheet import Worksheet

_REF_ERROR = "#REF!"
_RANGE = re.compile(
    r"^(?P<sheet>(?:'(?:[^']|'')+'|[^'!]+)!)?"
    r"(?P<c1>\$?[A-Za-z]{1,3})?(?P<d1>\$?)(?P<r1>\d+)"
    r"(?::(?P<c2>\$?[A-Za-z]{1,3})?(?P<d2>\$?)(?P<r2>\d+))?$"
)


class RowShift:
    """How row numbers change when `count` rows are inserted before row `at`,
    or, with a negative count, deleted starting at row `at`."""

    def __init__(self, sheet: str, at: int, count: int) -> None:
        self.sheet = sheet
        self.at = at
        self.count = count

    def span(self, first: int, last: int, grow: bool = False) -> tuple[int, int] | None:
        """Where rows first..last end up; None if they were all deleted."""
        if self.count > 0:
            if first >= self.at:
                first += self.count
            if last >= self.at or (grow and last == self.at - 1):
                last += self.count
            return first, last
        end = self.at - self.count  # first row below the deleted block
        if first >= end:
            first += self.count
        elif first >= self.at:
            first = self.at
        if last >= end:
            last += self.count
        elif last >= self.at:
            last = self.at - 1
        return (first, last) if first <= last else None

    def reference(self, ref: str, home_sheet: str, grow: bool = False) -> str:
        """Shift one reference such as B2, $A$1:$B$9, 3:4, or 'My Sheet'!B2.
        Anything else, or a reference to another sheet, comes back as is."""
        match = _RANGE.match(ref)
        if not match:
            return ref
        prefix = match["sheet"] or ""
        target = prefix[:-1].strip("'").replace("''", "'") if prefix else home_sheet
        if target.lower() != self.sheet.lower():
            return ref
        first = int(match["r1"])
        is_range = match["r2"] is not None
        if not is_range and match["c1"] is None:
            return ref  # a plain number
        moved = self.span(
            first, int(match["r2"]) if is_range else first, grow=grow and is_range
        )
        if moved is None:
            return prefix + _REF_ERROR
        start = f"{match['c1'] or ''}{match['d1']}{moved[0]}"
        if not is_range:
            return prefix + start
        return f"{prefix}{start}:{match['c2'] or ''}{match['d2']}{moved[1]}"

    def formula(self, formula: str, home_sheet: str, grow: bool = False) -> str:
        """Shift every reference inside a formula, leaving text alone."""
        try:
            tokens = Tokenizer(formula)
        except TokenizerError:
            return formula
        for token in tokens.items:
            if token.type == Token.OPERAND and token.subtype == Token.RANGE:
                token.value = self.reference(token.value, home_sheet, grow)
        return tokens.render()

    def area(self, ref: str, grow: bool = False) -> str | None:
        """Shift a plain A1 range on this sheet; None if it was deleted."""
        moved = self.reference(ref, self.sheet, grow)
        return None if _REF_ERROR in moved else moved


def check_formula(ws: Worksheet, row: int, column: int, value) -> None:
    """Reject a formula that adds up its own cell, which Excel shows as 0."""
    if not isinstance(value, str) or not value.startswith("="):
        return
    try:
        tokens = Tokenizer(value).items
    except TokenizerError:
        return
    for token in tokens:
        if token.type != Token.OPERAND or token.subtype != Token.RANGE:
            continue
        match = _RANGE.match(token.value)
        if not match or not match["c1"]:
            continue
        sheet = (match["sheet"] or "")[:-1].strip("'").replace("''", "'")
        if sheet and sheet.lower() != ws.title.lower():
            continue
        area = token.value.rpartition("!")[2].replace("$", "")
        first_col, first_row, last_col, last_row = range_boundaries(area)
        if first_col <= column <= last_col and first_row <= row <= last_row:
            cell = f"{get_column_letter(column)}{row}"
            raise ValueError(
                f"{value} in {cell} of sheet {ws.title!r} includes its own cell, "
                "a circular reference"
            )


_SIMPLE_SUM = re.compile(
    r"^=\s*SUM\(\s*\$?([A-Z]{1,3})\$?\d+:\$?([A-Z]{1,3})\$?(\d+)\s*\)$", re.IGNORECASE
)


def short_totals(wb: Workbook) -> list[str]:
    """Warnings for totals that stop short of the numbers right above them, the
    same slip Excel marks with 'formula omits adjacent cells'."""
    found = []
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            if not (isinstance(row[0].value, str) and "total" in row[0].value.lower()):
                continue
            for cell in row[1:]:
                match = _SIMPLE_SUM.match(cell.value) if isinstance(cell.value, str) else None
                if not match or {match[1].upper(), match[2].upper()} != {cell.column_letter}:
                    continue
                skipped = [
                    ws.cell(r, cell.column)
                    for r in range(int(match[3]) + 1, cell.row)
                ]
                if skipped and all(
                    isinstance(c.value, (int, float)) and not isinstance(c.value, bool)
                    for c in skipped
                ):
                    cells = ", ".join(c.coordinate for c in skipped[:5])
                    found.append(
                        f"{cell.value} in {cell.coordinate} of sheet {ws.title!r} "
                        f"leaves out {cells}. Fix it if that was not intended."
                    )
    return found


def insert_rows(wb: Workbook, ws: Worksheet, at: int, rows: list[list]) -> RowShift:
    """Insert rows of values above row `at`, styled like the data around them."""
    if at > ws.max_row + 1:
        raise ValueError(
            f"before_row {at} is past the end of sheet {ws.title!r} ({ws.max_row} rows)"
        )
    shift = RowShift(ws.title, at, len(rows))
    _move(wb, ws, shift, lambda: ws.insert_rows(at, len(rows)))
    for i, values in enumerate(rows):
        fill_row(ws, at + i, values, style_row=_style_source(ws, at + i, at + len(rows)))
    return shift


def delete_rows(wb: Workbook, ws: Worksheet, first: int, count: int) -> RowShift:
    if first + count - 1 > ws.max_row:
        raise ValueError(
            f"rows {first}-{first + count - 1} are past the end of sheet "
            f"{ws.title!r} ({ws.max_row} rows)"
        )
    shift = RowShift(ws.title, first, -count)
    _move(wb, ws, shift, lambda: ws.delete_rows(first, count))
    return shift


def append_rows(ws: Worksheet, rows: list[list]) -> None:
    for values in rows:
        at = ws.max_row + 1
        if at == 2 and all(cell.value is None for cell in ws[1]):
            at = 1  # an empty sheet
        fill_row(ws, at, values, style_row=_style_source(ws, at, at + 1))


def fill_row(ws: Worksheet, row: int, values: list, style_row: int | None) -> None:
    width = max(len(values), ws.max_column if style_row else 0)
    for column in range(1, width + 1):
        cell = ws.cell(row, column)
        if column <= len(values):
            check_formula(ws, row, column, values[column - 1])
            cell.value = values[column - 1]
        if style_row:
            cell._style = copy.copy(ws.cell(style_row, column)._style)


def _style_source(ws: Worksheet, row: int, below: int) -> int | None:
    """The row a new row should copy its look from: two rows up, so zebra
    stripes carry on, or else the nearest neighbor that is a data row."""

    def is_data(candidate: int) -> bool:
        cells = ws[candidate] if 1 <= candidate <= ws.max_row else ()
        used = [cell for cell in cells if cell.value is not None]
        # Header and total rows are the ones set in bold.
        return bool(used) and not any(cell.font.b for cell in used)

    if is_data(row - 1):
        return row - 2 if is_data(row - 2) else row - 1
    return below if is_data(below) else None


def _move(wb: Workbook, ws: Worksheet, shift: RowShift, move_cells: Callable) -> None:
    # Rewrite formulas first, while every cell still knows its old row.
    for sheet in wb.worksheets:
        for row in sheet.iter_rows():
            for cell in row:
                _shift_cell(cell, sheet, ws, shift)

    merged = [str(area) for area in ws.merged_cells.ranges]
    for area in merged:
        ws.unmerge_cells(area)
    heights = {
        row: dim for row, dim in ws.row_dimensions.items() if row >= shift.at
    }
    for row in heights:
        del ws.row_dimensions[row]

    move_cells()

    for area in merged:
        if (moved := shift.area(area)) and ":" in moved:
            first_col, first_row, last_col, last_row = range_boundaries(moved)
            if (first_col, first_row) != (last_col, last_row):
                ws.merge_cells(moved)
    for row, dim in heights.items():
        if span := shift.span(row, row):
            dim.index = span[0]
            ws.row_dimensions[span[0]] = dim
    for row in ws.iter_rows(min_row=shift.at):
        for cell in row:
            if cell.hyperlink:
                cell.hyperlink.ref = cell.coordinate

    _shift_sheet_ranges(wb, ws, shift)


def _shift_cell(cell, sheet: Worksheet, ws: Worksheet, shift: RowShift) -> None:
    value = cell.value
    # Totals sit below the data they add up, on the same sheet.
    grow = sheet is ws and cell.row >= shift.at
    if isinstance(value, str) and value.startswith("=") and cell.data_type == "f":
        cell.value = shift.formula(value, sheet.title, grow)
    elif isinstance(value, ArrayFormula):
        if isinstance(value.text, str):
            value.text = shift.formula(value.text, sheet.title, grow)
        if sheet is ws:
            value.ref = shift.area(value.ref) or value.ref


def _shift_sheet_ranges(wb: Workbook, ws: Worksheet, shift: RowShift) -> None:
    for table in ws.tables.values():
        table.ref = shift.area(table.ref, grow=True) or table.ref
        if table.autoFilter and table.autoFilter.ref:
            table.autoFilter.ref = (
                shift.area(table.autoFilter.ref, grow=True) or table.autoFilter.ref
            )
    if ws.auto_filter.ref:
        ws.auto_filter.ref = shift.area(ws.auto_filter.ref, grow=True)

    for validation in list(ws.data_validations.dataValidation):
        areas = _shift_areas(validation.sqref, shift)
        if areas:
            validation.sqref = MultiCellRange(areas)
        else:
            ws.data_validations.dataValidation.remove(validation)

    formats = ConditionalFormattingList()
    for conditional in ws.conditional_formatting:
        if areas := _shift_areas(conditional.sqref, shift):
            for rule in conditional.rules:
                rule.formula = [
                    shift.formula("=" + f, ws.title)[1:] for f in rule.formula
                ]
                formats.add(" ".join(areas), rule)
    ws.conditional_formatting = formats

    for sheet in wb.worksheets:
        names = [*sheet.defined_names.values()]
        if sheet is wb.worksheets[0]:
            names += wb.defined_names.values()
        for name in names:
            if name.attr_text:
                name.attr_text = shift.formula("=" + name.attr_text, sheet.title)[1:]
    if ws.print_area:
        ws.print_area = _shift_areas(ws._print_area, shift)


def _shift_areas(ranges, shift: RowShift) -> list[str]:
    moved = (shift.area(str(area), grow=True) for area in ranges.ranges)
    return [area for area in moved if area]
