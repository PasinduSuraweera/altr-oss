"""Row changes, formatting, and drawings that must survive an edit."""

import zipfile

import pytest
import xlsxwriter
from openpyxl import load_workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table

from altr.rows import RowShift
from altr.tools import dispatch


def _edit(path, *edits):
    outcome = dispatch(
        "edit_spreadsheet", {"path": str(path), "edits": list(edits)}, path.parent
    )
    assert outcome["ok"], outcome
    return load_workbook(str(path))


@pytest.fixture
def budget(tmp_path):
    outcome = dispatch("create_spreadsheet", {"filename": "b.xlsx", "sheets": [
        {"name": "Costs",
         "columns": [{"header": "Item"}, {"header": "Cost", "number_format": "$#,##0"}],
         "rows": [["Hosting", 30], ["CI", 20], ["Email", 10], ["Total", "=SUM(B2:B4)"]],
         "charts": [{"title": "Costs"}]},
        {"name": "Summary", "rows": [["All", "=Costs!B5*2"], ["Text", '="Costs!B5"']]},
    ]}, tmp_path)
    assert outcome["ok"], outcome
    return tmp_path / "b.xlsx"


def test_insert_above_total_extends_total_and_chart(budget):
    wb = _edit(budget, {"op": "insert_rows", "sheet": "Costs", "before_row": 5,
                        "rows": [["Backups", 40], ["Domains", 5]]})
    ws = wb["Costs"]
    assert [row[0].value for row in ws.iter_rows()] == [
        "Item", "Hosting", "CI", "Email", "Backups", "Domains", "Total"]
    assert ws["B7"].value == "=SUM(B2:B6)"
    assert ws["B5"].number_format == "$#,##0" and not ws["B5"].font.b
    assert ws["A7"].font.b
    assert ws._charts[0].series[0].val.numRef.f == "'Costs'!$B$2:$B$6"
    assert wb["Summary"]["B1"].value == "=Costs!B7*2"
    assert wb["Summary"]["B2"].value == '="Costs!B5"'  # text, not a reference


def test_delete_rows_shrinks_total_and_chart(budget):
    wb = _edit(budget, {"op": "delete_rows", "sheet": "Costs", "first_row": 3, "count": 2})
    assert wb["Costs"]["B3"].value == "=SUM(B2:B2)"
    assert wb["Costs"]._charts[0].series[0].val.numRef.f == "'Costs'!$B$2:$B$2"
    assert wb["Summary"]["B1"].value == "=Costs!B3*2"


@pytest.mark.parametrize(
    ("at", "count", "formula", "expected"),
    [
        (3, 1, "=A1+A3+$A$4", "=A1+A4+$A$5"),
        (3, 1, "=SUM(A1:A5)", "=SUM(A1:A6)"),
        (3, 1, "=SUM(A1:A2)", "=SUM(A1:A2)"),
        (3, 1, "=SUM(3:4)", "=SUM(4:5)"),
        (3, 1, "=SUM(A:A)+Rate", "=SUM(A:A)+Rate"),
        (3, 1, "='My Data'!B3+Other!B3", "='My Data'!B4+Other!B3"),
        (3, 1, '=IF(A3="A3",3,4)', '=IF(A4="A3",3,4)'),
        (3, -1, "=A3+A4", "=#REF!+A3"),
        (3, -2, "=SUM(A2:A4)", "=SUM(A2:A2)"),
        (3, -2, "=SUM(A3:A4)", "=SUM(#REF!)"),
        (3, -2, "=SUM(A4:A9)", "=SUM(A3:A7)"),
    ],
)
def test_formula_shifting(at, count, formula, expected):
    assert RowShift("My Data", at, count).formula(formula, "My Data") == expected


def test_row_shift_moves_everything_attached_to_rows(tmp_path):
    path = tmp_path / "x.xlsx"
    from openpyxl import Workbook

    wb = Workbook()
    ws = wb.active
    for row in (["K", "V"], ["a", 1], ["b", 2], ["note", None]):
        ws.append(row)
    ws.merge_cells("A4:B4")
    ws.row_dimensions[4].height = 40
    ws.add_table(Table(displayName="T", ref="A1:B3"))
    rule = DataValidation(type="whole", operator="greaterThan", formula1="0")
    rule.add("B2:B3")
    ws.add_data_validation(rule)
    ws.conditional_formatting.add("B2:B3", CellIsRule(operator="lessThan", formula=["$B$3"]))
    ws["A4"].hyperlink = "https://example.com"
    ws.print_area = "A1:B4"
    wb.save(str(path))

    ws = _edit(path, {"op": "insert_rows", "sheet": "Sheet", "before_row": 3,
                      "rows": [["n", 9]]}).active
    assert [str(r) for r in ws.merged_cells.ranges] == ["A5:B5"]
    assert ws.row_dimensions[5].height == 40 and ws.row_dimensions[4].height is None
    assert ws.tables["T"].ref == "A1:B4"
    assert str(ws.data_validations.dataValidation[0].sqref) == "B2:B4"
    (formatting,) = ws.conditional_formatting
    assert str(formatting.sqref) == "B2:B4" and formatting.rules[0].formula == ["$B$4"]
    assert ws["A5"].hyperlink.ref == "A5"
    assert ws.print_area == "'Sheet'!$A$1:$B$5"


def test_format_cells(budget):
    ws = _edit(budget, {"op": "format_cells", "sheet": "costs", "range": "B:B",
                        "number_format": "0.00", "fill": "#ffeeaa", "color": "#C00000",
                        "bold": True})["Costs"]
    for row in range(1, 6):
        cell = ws.cell(row, 2)
        assert cell.number_format == "0.00" and cell.font.b
        assert cell.fill.start_color.rgb == "00FFEEAA"
    assert ws["A2"].number_format == "General"


def test_format_cells_rejects_huge_ranges(budget):
    outcome = dispatch("edit_spreadsheet", {"path": str(budget), "edits": [
        {"op": "format_cells", "sheet": "Costs", "range": "A1:XFD1048576", "bold": True}]},
        budget.parent)
    assert outcome["ok"] is False and "too large" in outcome["error"]


def test_append_rows_keeps_the_column_look(tmp_path):
    dispatch("create_spreadsheet", {"filename": "a.xlsx", "sheets": [
        {"name": "S", "columns": [{"header": "K"}, {"header": "V", "number_format": "0.0%"}],
         "rows": [["a", 0.1], ["b", 0.2]]}]}, tmp_path)
    ws = _edit(tmp_path / "a.xlsx",
               {"op": "append_rows", "sheet": "S", "rows": [["c", 0.3], ["d", 0.4]]})["S"]
    assert [ws.cell(r, 2).number_format for r in range(2, 6)] == ["0.0%"] * 4
    striped = [ws.cell(r, 1).fill.fill_type == "solid" for r in range(2, 6)]
    assert striped == [False, True, False, True]


def test_add_chart_then_insert_row(budget):
    ws = _edit(budget,
               {"op": "add_chart", "sheet": "Costs", "chart": {"kind": "line", "title": "New"}},
               {"op": "insert_rows", "sheet": "Costs", "before_row": 5, "rows": [["X", 1]]})["Costs"]
    assert [c.series[0].val.numRef.f for c in ws._charts] == ["'Costs'!$B$2:$B$5"] * 2
    old, new = (c.anchor._from.row for c in ws._charts)
    assert new >= old + 17  # below the first chart, not on top of it


@pytest.fixture
def rich(tmp_path):
    """A workbook with drawing features openpyxl cannot represent."""
    path = tmp_path / "rich.xlsx"
    wb = xlsxwriter.Workbook(str(path))
    ws = wb.add_worksheet("My Data")
    for i, row in enumerate([["M", "Rev"], ["Jan", 10], ["Feb", 14], ["Mar", 9]]):
        ws.write_row(i, 0, row)
    chart = wb.add_chart({"type": "column"})
    chart.add_series({
        "categories": "='My Data'!$A$2:$A$4", "values": "='My Data'!$B$2:$B$4",
        "gradient": {"colors": ["#FF0000", "#0000FF"]}, "trendline": {"type": "linear"}})
    ws.insert_chart("E2", chart)
    ws.insert_textbox("E20", "Keep me")
    boxed = wb.add_worksheet("Only a box")
    boxed.insert_textbox("B2", "Me too")
    chartsheet = wb.add_chartsheet("Chart sheet")
    full = wb.add_chart({"type": "bar"})
    full.add_series({"values": "='My Data'!$B$2:$B$4"})
    chartsheet.set_chart(full)
    wb.close()
    return path


def _parts(path, folder):
    with zipfile.ZipFile(path) as z:
        assert len(z.namelist()) == len(set(z.namelist()))
        return {n: z.read(n) for n in z.namelist() if n.startswith(folder) and n.endswith(".xml")}


def test_foreign_drawings_survive_byte_for_byte(rich):
    charts = sorted(_parts(rich, "xl/charts/").values())
    wb = _edit(rich, {"op": "set_cells", "sheet": "My Data", "cells": {"B2": 99}})
    assert wb["My Data"]["B2"].value == 99
    assert sorted(_parts(rich, "xl/charts/").values()) == charts
    drawings = b"".join(_parts(rich, "xl/drawings/").values())
    assert b"Keep me" in drawings and b"Me too" in drawings
    # A second edit must still find everything the first one put back.
    _edit(rich, {"op": "set_cells", "sheet": "My Data", "cells": {"B3": 1}})
    assert sorted(_parts(rich, "xl/charts/").values()) == charts


def test_foreign_charts_follow_inserted_rows_and_accept_new_charts(rich):
    wb = _edit(rich,
               {"op": "insert_rows", "sheet": "My Data", "before_row": 5, "rows": [["Apr", 20]]},
               {"op": "add_chart", "sheet": "My Data", "chart": {"title": "Added"}})
    assert len(wb["My Data"]._charts) == 2
    charts = _parts(rich, "xl/charts/").values()
    assert len(charts) == 3
    assert sum(b"$B$2:$B$5" in chart for chart in charts) == 3
    assert any(b"gradFill" in c and b"trendline" in c for c in charts)
    drawings = b"".join(_parts(rich, "xl/drawings/").values())
    assert b"Keep me" in drawings


def test_every_part_is_declared_and_every_relationship_resolves(rich):
    _edit(rich, {"op": "add_chart", "sheet": "My Data", "chart": {"title": "Added"}},
          {"op": "add_sheet", "sheet": {"name": "N", "columns": [{"header": "a"}, {"header": "b"}],
                                        "rows": [["x", 1]], "charts": [{"title": "T"}]}})
    import posixpath
    from lxml import etree

    with zipfile.ZipFile(rich) as z:
        names = set(z.namelist())
        types = etree.fromstring(z.read("[Content_Types].xml"))
        declared = {e.get("PartName").lstrip("/") for e in types if e.get("PartName")}
        assert declared <= names
        assert {n for n in names if "/charts/chart" in n or "/drawings/drawing" in n
                if n.endswith(".xml")} <= declared
        for name in names:
            if name.endswith(".rels"):
                folder = "/" + posixpath.dirname(posixpath.dirname(name))
                for rel in etree.fromstring(z.read(name)):
                    if rel.get("TargetMode") != "External":
                        target = posixpath.normpath(posixpath.join(folder, rel.get("Target")))
                        assert target.lstrip("/") in names


def test_sparklines_are_reported_as_lost(tmp_path):
    path = tmp_path / "s.xlsx"
    wb = xlsxwriter.Workbook(str(path))
    ws = wb.add_worksheet("S")
    ws.write_row(0, 0, [1, 2, 3])
    ws.add_sparkline("E1", {"range": "S!A1:C1"})
    wb.close()
    outcome = dispatch("edit_spreadsheet", {"path": str(path), "edits": [
        {"op": "set_cells", "sheet": "S", "cells": {"A1": 5}}]}, tmp_path)
    assert outcome["ok"] and "sparklines" in outcome["warning"]
