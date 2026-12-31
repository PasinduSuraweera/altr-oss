"""Shapes taken from what real small models sent during the benchmark."""

import json

import httpx
import pytest
from openai import InternalServerError
from openpyxl import load_workbook
from pptx import Presentation

from altr.repair import number_from_text
from altr.tools import dispatch

_SHEETS = [{"name": "S", "columns": [{"header": "K"}, {"header": "V"}], "rows": [["a", 1]]}]


@pytest.mark.parametrize("encode", [json.dumps, repr])
def test_lists_sent_as_strings(tmp_path, encode):
    outcome = dispatch(
        "create_spreadsheet", {"filename": "a.xlsx", "sheets": encode(_SHEETS)}, tmp_path
    )
    assert outcome["ok"], outcome


def test_strings_nested_inside_strings_and_unions(tmp_path):
    sheet = {**_SHEETS[0], "rows": json.dumps([["a", 1]]), "columns": json.dumps([{"header": "K"}])}
    assert dispatch("create_spreadsheet", {"filename": "a.xlsx", "sheets": json.dumps([sheet])},
                    tmp_path)["ok"]
    edits = json.dumps([{"op": "append_rows", "sheet": "S", "rows": "[['b', 2]]"}])
    outcome = dispatch(
        "edit_spreadsheet", {"path": str(tmp_path / "a.xlsx"), "edits": edits}, tmp_path
    )
    assert outcome["ok"], outcome
    assert load_workbook(str(tmp_path / "a.xlsx"))["S"]["B3"].value == 2


def test_real_errors_inside_a_string_are_the_ones_reported(tmp_path):
    outcome = dispatch(
        "create_spreadsheet", {"filename": "a.xlsx", "sheets": '[{"rows": [["a"]]}]'}, tmp_path
    )
    assert outcome["ok"] is False and "sheets[0]: missing 'name' (you sent: rows)" in outcome["error"]
    outcome = dispatch("create_spreadsheet", {"filename": "a.xlsx", "sheets": "a sheet"}, tmp_path)
    assert outcome["ok"] is False and "sheets: must be a list, not a string" in outcome["error"]


@pytest.mark.parametrize(("given", "expected"), [
    ("320", 320), ("-4.50", -4.5), (" 7 ", 7), ("0", 0), ("0771234567", "0771234567"),
    ("12345678901234567890", "12345678901234567890"), ("1e5", "1e5"), ("=SUM(A1)", "=SUM(A1)"),
    ("Total", "Total"), (True, True), (None, None),
])
def test_number_from_text(given, expected):
    assert number_from_text(given) == expected


def test_text_numbers_are_stored_as_numbers(tmp_path):
    sheet = {"name": "S", "columns": [{"header": "K"}, {"width": 10}],
             "rows": [["Hosting", "320"], ["Total", "=SUM(B2:B2)"]]}
    assert dispatch("create_spreadsheet", {"filename": "a.xlsx", "sheets": [sheet]}, tmp_path)["ok"]
    assert load_workbook(str(tmp_path / "a.xlsx"))["S"]["B2"].value == 320


def test_slide_title_left_on_the_chart(tmp_path):
    chart = {"kind": "line", "title": "Users", "categories": ["Q1"],
             "series": [{"name": "U", "values": [1]}]}
    outcome = dispatch("create_presentation", {"filename": "a.pptx", "slides": [
        {"layout": "chart", "chart": chart}]}, tmp_path)
    assert outcome["ok"], outcome
    assert Presentation(str(tmp_path / "a.pptx")).slides[0].shapes.title.text == "Users"


def test_reading_a_short_sheet_does_not_pad_it(tmp_path):
    dispatch("create_spreadsheet", {"filename": "a.xlsx", "sheets": _SHEETS}, tmp_path)
    outcome = dispatch("read_office_file", {"path": str(tmp_path / "a.xlsx")}, tmp_path)
    (sheet,) = outcome["content"]["sheets"]
    assert sheet["rows"] == {"1": ["K", "V"], "2": ["a", 1]}
    assert (sheet["rows_shown"], sheet["total_rows"]) == (2, 2)


def _server_error(message):
    request = httpx.Request("POST", "http://localhost/v1/chat/completions")
    return InternalServerError(message, response=httpx.Response(500, request=request), body=None)


def test_unparseable_tool_calls_go_back_to_the_model(tmp_path):
    from altr.agent import OfficeAgent
    from test_agent import FakeClient, _response

    client = FakeClient([
        _server_error("Error code: 500 - invalid character '}' after array element"),
        _response(content="ok"),
    ])
    result = OfficeAgent(client=client, out_dir=tmp_path).run("make a doc")
    assert result.rounds == 2 and "not valid JSON" in result.errors[0]
    assert result.messages[-1] == {"role": "assistant", "content": "ok"}

    client = FakeClient([_server_error("out of memory")])
    with pytest.raises(InternalServerError):
        OfficeAgent(client=client, out_dir=tmp_path).run("make a doc")


# --- type names, explanations, and ignored fields -----------------------------


def test_type_names_in_other_spellings(tmp_path):
    outcome = dispatch("create_document", {"filename": "a.docx", "blocks": [
        {"type": "Heading", "text": "H"}, {"type": "BulletList", "items": ["a"]},
        {"type": "bullets", "items": ["a"]}, {"type": "ordered_list", "items": ["a"]},
        {"type": "Page Break"}]}, tmp_path)
    assert outcome == {"ok": True, "file": str(tmp_path / "a.docx")}


def _error(tmp_path, tool, **arguments):
    outcome = dispatch(tool, arguments, tmp_path)
    assert outcome["ok"] is False
    assert "pydantic" not in outcome["error"]
    return outcome["error"]


def test_errors_say_what_to_do(tmp_path):
    error = _error(tmp_path, "create_spreadsheet", filename="a.xlsx",
                   sheets=[{"name": "S", "columns": ["Item"], "data": [["a"]]}])
    assert "sheets[0]: missing 'rows' (you sent: name, columns, data)" in error

    error = _error(tmp_path, "create_document", filename="a.docx",
                   blocks=[{"type": "poem", "text": "x"}, {"text": "y"}])
    assert "blocks[0]: 'type' cannot be 'poem', use one of: heading, paragraph" in error
    assert "blocks[1]: missing 'type'" in error

    error = _error(tmp_path, "edit_document", path="a.docx", edits='[{"op": "x"]')
    assert "must be a list, not a string. It is not valid JSON either" in error

    error = _error(tmp_path, "create_document", filename="a.docx",
                   blocks=[{"type": "nope"}] * 9)
    assert error.endswith("and 4 more")


def test_ignored_fields_are_reported(tmp_path):
    sheet = {**_SHEETS[0], "charts": [{"title": "T", "value_axis_title": "USD"}]}
    outcome = dispatch("create_spreadsheet", {"filename": "a.xlsx", "sheets": [sheet]}, tmp_path)
    assert outcome["ok"]
    assert "sheets[0].charts[0].value_axis_title (valid here: " in outcome["warning"]
    assert "y_title" in outcome["warning"]


def test_column_names_in_other_shapes(tmp_path):
    sheet = {**_SHEETS[0], "columns": ["Item", {"name": "Cost"}]}
    assert dispatch("create_spreadsheet", {"filename": "a.xlsx", "sheets": [sheet]}, tmp_path)["ok"]
    ws = load_workbook(str(tmp_path / "a.xlsx"))["S"]
    assert [c.value for c in ws[1]] == ["Item", "Cost"]


def test_chart_survives_bad_columns_and_blank_padding(tmp_path):
    sheet = {"name": "S", "rows": [["a", 1], ["b", 2], ["Total", "=SUM(B1:B2)"], ["", ""]],
             "charts": [{"title": "T", "value_columns": [1, 2, 3, 4]}]}
    assert dispatch("create_spreadsheet", {"filename": "a.xlsx", "sheets": [sheet]}, tmp_path)["ok"]
    (chart,) = load_workbook(str(tmp_path / "a.xlsx"))["S"]._charts
    assert [s.val.numRef.f for s in chart.series] == ["'S'!$B$1:$B$2"]


def test_circular_totals_are_rejected(tmp_path):
    sheet = {**_SHEETS[0], "rows": [["a", 1], ["Total", "=SUM(B2:B2)"]]}
    dispatch("create_spreadsheet", {"filename": "a.xlsx", "sheets": [sheet]}, tmp_path)
    path = tmp_path / "a.xlsx"
    before = path.read_bytes()
    for formula in ("=SUM(B2:B3)", "=S!B3+1", "=SUM(B:B)"):
        outcome = dispatch("edit_spreadsheet", {"path": str(path), "edits": [
            {"op": "set_cells", "sheet": "S", "cells": {"B3": formula}}]}, tmp_path)
        if formula != "=SUM(B:B)":
            assert "circular reference" in outcome["error"]
            assert path.read_bytes() == before
    outcome = dispatch("edit_spreadsheet", {"path": str(path), "edits": [
        {"op": "set_cells", "sheet": "S", "cells": {"B3": "=SUM(Other!B2:B3)"}}]}, tmp_path)
    assert outcome["ok"]


def test_examples_in_tool_descriptions_are_valid():
    from altr.repair import validate
    from altr.tools import _EXAMPLES, _REGISTRY

    assert set(_EXAMPLES) == set(_REGISTRY) - {"read_office_file"}
    for name, example in _EXAMPLES.items():
        _, ignored = validate(_REGISTRY[name].spec_cls, example)
        assert ignored == []


# --- calls written as text ----------------------------------------------------

_CALL = {"filename": "a.docx", "blocks": [{"type": "paragraph", "text": "x"}]}


def _run(tmp_path, *replies):
    from altr.agent import OfficeAgent
    from test_agent import FakeClient, _response

    client = FakeClient([_response(content=reply) for reply in replies])
    return OfficeAgent(client=client, out_dir=tmp_path).run("make a doc")


def test_tool_call_written_as_text_is_run(tmp_path):
    text = "Sure: " + json.dumps({"name": "create_document", "parameters": _CALL})
    result = _run(tmp_path, text, "Created a.docx.")
    assert result.files == [tmp_path / "a.docx"] and result.errors == []
    text = f"create_document({json.dumps(_CALL)})"
    assert _run(tmp_path, text, "Done.").files == [tmp_path / "a.docx"]


@pytest.mark.parametrize("stall", ["", "create_document({", '{"name": "create_document", "par'])
def test_stalled_models_are_nudged_twice_at_most(tmp_path, stall):
    result = _run(tmp_path, stall, stall, stall)
    assert result.rounds == 3 and len(result.errors) == 2 and result.reply == stall


def test_ordinary_answers_are_not_nudged(tmp_path):
    result = _run(tmp_path, "I use create_document for that. What should it say?")
    assert result.rounds == 1 and result.errors == []


def test_header_repeated_as_the_first_row_is_dropped(tmp_path):
    sheet = {"name": "S", "columns": [{"header": "Item"}, {"header": "Cost"}],
             "rows": [["item", "Cost"], ["a", 1], ["Total", "=SUM(B2:B2)"]]}
    assert dispatch("create_spreadsheet", {"filename": "a.xlsx", "sheets": [sheet]}, tmp_path)["ok"]
    ws = load_workbook(str(tmp_path / "a.xlsx"))["S"]
    assert [row[0].value for row in ws.iter_rows()] == ["Item", "a", "Total"]


def test_sheet_name_is_optional_only_when_unambiguous(tmp_path):
    path = str(tmp_path / "a.xlsx")
    edits = [{"op": "set_cells", "cells": {"A9": "x"}}]
    dispatch("create_spreadsheet", {"filename": "a.xlsx", "sheets": _SHEETS}, tmp_path)
    assert dispatch("edit_spreadsheet", {"path": path, "edits": edits}, tmp_path)["ok"]
    two = [_SHEETS[0], {**_SHEETS[0], "name": "T"}]
    dispatch("create_spreadsheet", {"filename": "a.xlsx", "sheets": two}, tmp_path)
    outcome = dispatch("edit_spreadsheet", {"path": path, "edits": edits}, tmp_path)
    assert outcome["ok"] is False and "has ['S', 'T']" in outcome["error"]


@pytest.mark.parametrize(("typed", "footer"), [
    ("Page X of Y", ""), ("Confidential | Page X of Y", "Confidential"),
    ("Page {page} of {total}", ""), ("Page # / #", ""), ("Page [number]", ""),
])
def test_typed_out_page_numbers_become_real_ones(tmp_path, typed, footer):
    dispatch("create_document", {"filename": "a.docx", "footer": typed,
             "blocks": [{"type": "paragraph", "text": "x"}]}, tmp_path)
    outcome = dispatch("read_office_file", {"path": str(tmp_path / "a.docx")}, tmp_path)
    expected = {"page_numbers": True, **({"footer": footer} if footer else {})}
    assert outcome["content"]["page_setup"] == expected


def test_ordinary_footers_are_left_alone(tmp_path):
    for footer in ("See page 4", "Page Xavier", "Front page news"):
        dispatch("create_document", {"filename": "a.docx", "footer": footer,
                 "blocks": [{"type": "paragraph", "text": "x"}]}, tmp_path)
        outcome = dispatch("read_office_file", {"path": str(tmp_path / "a.docx")}, tmp_path)
        assert outcome["content"]["page_setup"] == {"footer": footer}


def test_totals_that_stop_short_are_pointed_out(tmp_path):
    def create(formula):
        sheet = {**_SHEETS[0], "rows": [["a", 1], ["b", 2], ["Total", formula]]}
        return dispatch("create_spreadsheet", {"filename": "a.xlsx", "sheets": [sheet]}, tmp_path)

    assert "leaves out B3" in create("=SUM(B2:B2)")["warning"]
    assert "warning" not in create("=SUM(B2:B3)")
    outcome = dispatch("edit_spreadsheet", {"path": str(tmp_path / "a.xlsx"), "edits": [
        {"op": "set_cells", "cells": {"B4": "=SUM(B2:B2)"}}]}, tmp_path)
    assert "leaves out B3" in outcome["warning"]
    assert "circular" in create("=SUM(B2:B4)")["error"]
