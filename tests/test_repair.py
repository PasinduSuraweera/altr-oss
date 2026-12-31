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
    assert outcome["ok"] is False and "sheets.0.name" in outcome["error"]
    outcome = dispatch("create_spreadsheet", {"filename": "a.xlsx", "sheets": "a sheet"}, tmp_path)
    assert outcome["ok"] is False and "valid list" in outcome["error"]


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
    assert sheet["rows"] == [["K", "V"], ["a", 1]]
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
