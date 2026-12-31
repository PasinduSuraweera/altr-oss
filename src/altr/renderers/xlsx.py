from __future__ import annotations

from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.chart.axis import ChartLines
from openpyxl.chart.data_source import NumFmt
from openpyxl.chart.marker import DataPoint
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.line import LineProperties
from openpyxl.styles import Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from ..rows import check_formula
from ..schemas import Sheet, SheetChart, SpreadsheetSpec
from ..theme import DEFAULT_THEME, Theme

_CHART_CLASSES = {"bar": BarChart, "line": LineChart, "pie": PieChart}
CHART_ROWS = 19  # rows a 9 cm chart covers, plus a gap, when stacking

_MIN_COL_WIDTH = 9
_MAX_COL_WIDTH = 40


def render_spreadsheet(
    spec: SpreadsheetSpec, out_dir: Path, theme: Theme = DEFAULT_THEME
) -> Path:
    from . import output_path

    wb = Workbook()
    wb.remove(wb.active)

    for sheet in spec.sheets:
        write_sheet(wb, sheet, theme)

    path = output_path(out_dir, spec.filename, ".xlsx")
    wb.save(str(path))
    return path


def write_sheet(wb: Workbook, sheet: Sheet, theme: Theme = DEFAULT_THEME) -> None:
    """Create and fill one styled worksheet (used by render and edit)."""
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", start_color=theme.accent_deep)
    band_fill = PatternFill("solid", start_color=theme.row_band)
    total_font = Font(bold=True, color=theme.ink)
    total_border = Border(top=Side(style="thin", color=theme.axis_line))

    ws = wb.create_sheet(title=sheet.name)
    width = max((len(row) for row in sheet.rows), default=len(sheet.columns))
    first_data_row = 1
    if sheet.columns:
        for i, col in enumerate(sheet.columns, start=1):
            cell = ws.cell(row=1, column=i, value=col.header)
            cell.font = header_font
            cell.fill = header_fill
        if sheet.freeze_header:
            ws.freeze_panes = "A2"
        first_data_row = 2

    total_row = _total_row_index(sheet.rows)
    for r, row in enumerate(sheet.rows):
        is_total = r == total_row
        for c in range(1, width + 1):
            if c <= len(row):
                check_formula(ws, r + first_data_row, c, row[c - 1])
            cell = ws.cell(
                row=r + first_data_row,
                column=c,
                value=row[c - 1] if c <= len(row) else None,
            )
            if is_total:
                cell.font = total_font
                cell.border = total_border
            elif r % 2 == 1:
                cell.fill = band_fill
            if c <= len(sheet.columns) and sheet.columns[c - 1].number_format:
                cell.number_format = sheet.columns[c - 1].number_format

    _size_columns(ws, sheet, width)
    for i, chart in enumerate(sheet.charts):
        _add_chart(
            ws, chart, sheet.rows, first_data_row, theme, anchor_row=2 + i * CHART_ROWS
        )


def _total_row_index(rows: list[list]) -> int | None:
    """The last row, if it reads as a summary row (e.g. 'Total', 'Grand total')."""
    if rows and rows[-1] and isinstance(rows[-1][0], str) and "total" in rows[-1][0].lower():
        return len(rows) - 1
    return None


def _size_columns(ws: Worksheet, sheet: Sheet, width: int) -> None:
    """Fit column widths to content unless the model specified one."""
    for c in range(1, width + 1):
        letter = get_column_letter(c)
        if c <= len(sheet.columns) and sheet.columns[c - 1].width:
            ws.column_dimensions[letter].width = sheet.columns[c - 1].width
            continue
        lengths = [len(sheet.columns[c - 1].header)] if c <= len(sheet.columns) else []
        lengths += [
            len(str(row[c - 1]))
            for row in sheet.rows
            if len(row) >= c and row[c - 1] is not None and not _is_formula(row[c - 1])
        ]
        if lengths:
            fitted = max(lengths) + 3  # padding; headers are bold and wider
            ws.column_dimensions[letter].width = max(
                _MIN_COL_WIDTH, min(_MAX_COL_WIDTH, fitted)
            )


def _is_formula(value) -> bool:
    return isinstance(value, str) and value.startswith("=")


def add_chart_to_sheet(
    ws: Worksheet, spec: SheetChart, theme: Theme, anchor_row: int
) -> None:
    """Chart the data an existing worksheet already holds (used by edit)."""
    rows = [list(row) for row in ws.iter_rows(values_only=True)]
    while rows and all(value is None for value in rows[-1]):
        rows.pop()
    has_header = bool(rows) and not any(
        isinstance(value, (int, float)) for value in rows[0]
    )
    first_data_row = 2 if has_header else 1
    if not _add_chart(
        ws, spec, rows[first_data_row - 1 :], first_data_row, theme, anchor_row
    ):
        raise ValueError(f"sheet {ws.title!r} has no numeric columns to chart; "
            "set value_columns to plot columns of formulas")


def _add_chart(
    ws: Worksheet,
    spec: SheetChart,
    rows: list[list],
    first_data_row: int,
    theme: Theme,
    anchor_row: int,
) -> bool:
    """Draw one chart beside the data; False if there is nothing to plot."""
    while rows and not any(value not in (None, "") for value in rows[-1]):
        rows = rows[:-1]  # blank padding would hide the total row
    if not rows:
        return False
    # Plot data rows only - a trailing 'Total' row would dwarf the categories.
    data_rows = len(rows) - (1 if _total_row_index(rows) is not None else 0)
    if not data_rows:
        return False
    last_row = first_data_row + data_rows - 1
    width = max(len(row) for row in rows)
    value_columns = [
        c for c in spec.value_columns or [] if c <= width and c != spec.label_column
    ] or _numeric_columns(rows, exclude=spec.label_column)
    if not value_columns:
        return False

    chart = _CHART_CLASSES[spec.kind]()
    chart.title = spec.title
    chart.title.overlay = False  # unset, viewers draw the title over the plot
    chart.width = 16
    chart.height = 9
    has_header = first_data_row > 1
    for col in value_columns:
        data = Reference(
            ws,
            min_col=col,
            min_row=1 if has_header else first_data_row,
            max_row=last_row,
        )
        chart.add_data(data, titles_from_data=has_header)
    categories = Reference(
        ws, min_col=spec.label_column, min_row=first_data_row, max_row=last_row
    )
    chart.set_categories(categories)
    _style_chart(chart, spec.kind, len(value_columns), data_rows, theme)
    if spec.kind != "pie":
        # Without an explicit format the axis reads like the cells it plots.
        cell_format = ws.cell(first_data_row, value_columns[0]).number_format
        _label_axes(chart, spec, spec.number_format or cell_format)
    anchor_col = get_column_letter(max(len(row) for row in rows) + 2)
    ws.add_chart(chart, f"{anchor_col}{anchor_row}")
    return True


def _label_axes(chart, spec: SheetChart, number_format: str) -> None:
    for axis, title in ((chart.x_axis, spec.x_title), (chart.y_axis, spec.y_title)):
        if title:
            axis.title = title
            axis.title.overlay = False
    if number_format != "General":
        chart.y_axis.numFmt = NumFmt(formatCode=number_format, sourceLinked=False)


def _style_chart(
    chart, kind: str, series_count: int, points: int, theme: Theme
) -> None:
    if kind == "pie":
        for i in range(points):
            point = DataPoint(idx=i)
            point.graphicalProperties.solidFill = theme.series_color(i)
            chart.series[0].dPt.append(point)
        return
    if series_count == 1:
        chart.legend = None  # a single series is named by the chart title
    for i, series in enumerate(chart.series):
        color = theme.series_color(i)
        if kind == "line":
            series.graphicalProperties.line.solidFill = color
            series.graphicalProperties.line.width = 28575  # 2.25pt in EMU
            series.smooth = False
        else:
            series.graphicalProperties.solidFill = color
            series.graphicalProperties.line.noFill = True
    # Explicit axis/gridline styling: unstyled openpyxl axes render with harsh
    # black gridlines (and hidden labels in some viewers).
    chart.x_axis.delete = False
    chart.y_axis.delete = False
    hairline = LineProperties(solidFill=theme.gridline, w=9525)  # 0.75pt
    chart.y_axis.majorGridlines = ChartLines(spPr=GraphicalProperties(ln=hairline))
    chart.x_axis.spPr = GraphicalProperties(ln=LineProperties(solidFill=theme.axis_line))


def _numeric_columns(rows: list[list], exclude: int) -> list[int]:
    """1-based indexes of columns holding any numeric data, used when the
    model omitted value_columns."""
    width = max(len(row) for row in rows)
    return [
        c
        for c in range(1, width + 1)
        if c != exclude
        and any(
            len(row) >= c and isinstance(row[c - 1], (int, float)) and not isinstance(row[c - 1], bool)
            for row in rows
        )
    ]
