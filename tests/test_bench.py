"""The benchmark is only worth running if its scoring is right, so a scripted
model that does each task properly must pass and one that cuts corners must
fail."""

import json
from types import SimpleNamespace

import pytest

from altr.agent import OfficeAgent
from altr.bench import (
    API_ERROR, FAILED_CHECKS, NO_FILE, PASS, TASKS, UNREADABLE,
    load_results, report, run_benchmark, run_trial,
)
from altr.cli import main

_ITEMS = [["Hosting", 320], ["Licenses", 150], ["Support", 90], ["Training", 210]]
_MONEY = [{"header": "Item"}, {"header": "Cost", "number_format": "$#,##0"}]
_CHART = {"title": "Users", "layout": "chart", "chart": {
    "kind": "line", "categories": ["Q1", "Q2", "Q3", "Q4"],
    "series": [{"name": "Users", "values": [120, 180, 260, 410]}]}}


def _bullets(title, **extra):
    return {"title": title, "bullets": ["a", "b", "c"], **extra}


def _sheet(rows, **extra):
    return {"sheets": [{"name": "Costs", "columns": _MONEY, "rows": rows, **extra}]}


GOOD = {
    "report": ("create_document", {"blocks": [{"type": "markdown", "text": (
        "# Background\n\nText.\n\n# Findings\n\n| A | B |\n|---|---|\n" + "| 1 | 2 |\n" * 4
        + "\n# Recommendations\n\n- a\n- b\n- c")}]}),
    "page-setup": ("create_document", {
        "blocks": [{"type": "paragraph", "text": "Policy"}],
        "header": "Acme Internal", "page_numbers": True, "watermark": "DRAFT"}),
    "budget": ("create_spreadsheet", _sheet([*_ITEMS, ["Total", "=SUM(B2:B5)"]])),
    "sheet-chart": ("create_spreadsheet", _sheet(
        [*_ITEMS, ["Total", "=B2+B3+B4+B5"]], charts=[{"title": "Costs", "y_title": "USD"}])),
    "deck": ("create_presentation", {"slides": [
        {"layout": "title", "title": "T"}, *(_bullets(t, notes="n") for t in "abcd")]}),
    "slide-chart": ("create_presentation", {"slides": [
        {"layout": "title", "title": "T"}, _CHART]}),
    "edit-document": ("edit_document", {"edits": [
        {"op": "replace_text", "find": "Falcon", "replace": "Condor"},
        {"op": "insert_blocks", "index": 2, "blocks": [
            {"type": "heading", "text": "Risks"}, {"type": "bullet_list", "items": ["a", "b"]}]}]}),
    "edit-spreadsheet": ("edit_spreadsheet", {"edits": [
        {"op": "insert_rows", "sheet": "Costs", "before_row": 5, "rows": [["Training", 210]]}]}),
}

BAD = {
    "report": ("create_document", {"blocks": [{"type": "heading", "text": "Findings"}]}),
    "page-setup": ("create_document", {"blocks": [{"type": "paragraph", "text": "DRAFT"}]}),
    "budget": ("create_spreadsheet", _sheet([*_ITEMS, ["Total", 770]])),
    "sheet-chart": ("create_spreadsheet", _sheet(
        [*_ITEMS, ["Sum", "=SUM(B2:B5)"]], charts=[{"title": "Costs"}])),
    "deck": ("create_presentation", {"slides": [_bullets(t) for t in "abcde"]}),
    "slide-chart": ("create_presentation", {"slides": [_bullets("Users")]}),
    "edit-document": ("edit_document", {"edits": [
        {"op": "replace_text", "find": "Falcon", "replace": "Condor"},
        {"op": "append_blocks", "blocks": [{"type": "heading", "text": "Risks"}]}]}),
    "edit-spreadsheet": ("edit_spreadsheet", {"edits": [
        {"op": "append_rows", "sheet": "Costs", "rows": [["Training", 210]]}]}),
}


class ScriptedClient:
    """Answers with the given tool call (or exception), then says it is done."""

    def __init__(self, *turns):
        self.turns = list(turns)
        self.chat = SimpleNamespace(completions=SimpleNamespace(create=self._create))

    def _create(self, **_):
        turn = self.turns.pop(0) if self.turns else None
        if isinstance(turn, Exception):
            raise turn
        calls = None
        if turn:
            function = SimpleNamespace(name=turn[0], arguments=json.dumps(turn[1]))
            calls = [SimpleNamespace(id="c", function=function)]
        message = SimpleNamespace(content="done", tool_calls=calls)
        return SimpleNamespace(choices=[SimpleNamespace(message=message)])


def _agent_for(task, answer, out_dir):
    name, args = answer
    where = {"filename": task.filename} if name.startswith("create") else {
        "path": str(out_dir / task.filename)}
    return OfficeAgent(client=ScriptedClient((name, {**where, **args})), out_dir=out_dir)


@pytest.mark.parametrize("task", TASKS.values(), ids=lambda t: t.id)
def test_scoring(task, tmp_path):
    good = run_trial(_agent_for(task, GOOD[task.id], tmp_path / "good"), task)
    assert good["status"] == PASS, good
    bad = run_trial(_agent_for(task, BAD[task.id], tmp_path / "bad"), task)
    assert bad["status"] == FAILED_CHECKS, bad


def _trial(tmp_path, task_id, *turns):
    agent = OfficeAgent(client=ScriptedClient(*turns), out_dir=tmp_path)
    return run_trial(agent, TASKS[task_id])


def test_failure_kinds(tmp_path):
    assert _trial(tmp_path / "a", "budget")["status"] == NO_FILE
    assert _trial(tmp_path / "b", "edit-document")["status"] == NO_FILE  # seed left as is
    failed = _trial(tmp_path / "c", "budget", RuntimeError("boom"))
    assert failed["status"] == API_ERROR and "boom" in failed["error"]

    class Vandal(OfficeAgent):
        def run(self, prompt):
            (self.out_dir / "budget.xlsx").write_text("not a workbook")
            return super().run(prompt)

    agent = Vandal(client=ScriptedClient(), out_dir=tmp_path / "d")
    assert run_trial(agent, TASKS["budget"])["status"] == UNREADABLE


def test_corrected_tool_errors_are_counted(tmp_path):
    name, args = GOOD["budget"]
    record = _trial(tmp_path, "budget", (name, {}), (name, {"filename": "budget.xlsx", **args}))
    assert record["status"] == PASS
    assert record["rounds"] == 3 and len(record["tool_errors"]) == 1
    transcript = json.loads((tmp_path / "transcript.json").read_text())
    assert [m["role"] for m in transcript] == ["user"] + ["assistant", "tool"] * 2 + ["assistant"]


def test_run_resumes_and_retries_only_api_errors(tmp_path):
    started = []
    turns = {"m1": [("nope", {})], "m2": [RuntimeError("down")]}

    def make_agent(model, out_dir):
        started.append(model)
        return OfficeAgent(client=ScriptedClient(*turns[model]), out_dir=out_dir)

    def run():
        started.clear()
        return run_benchmark(["m1", "m2"], make_agent, tmp_path, ["budget"], 2, log=lambda _: None)

    results = run()
    assert started == ["m1", "m1", "m2", "m2"]
    with results.open("a") as f:
        f.write('{"model": "m1", "ta')  # an interrupted write
    run()
    assert started == ["m2", "m2"]
    assert len(load_results(results)) == 4


def test_report():
    def record(model, task, trial, status, **checks):
        return {"model": model, "task": task, "trial": trial, "status": status,
                "checks": checks, "rounds": 2, "tool_errors": [], "seconds": 1.0}

    text = report([
        record("weak", "budget", 1, FAILED_CHECKS, total=False),
        record("strong", "budget", 1, PASS, total=True),
        record("strong", "budget", 2, API_ERROR),
        record("offline", "budget", 1, API_ERROR),
    ])
    assert "| strong | 1/1 | 100% |" in text  # the API error is not held against it
    assert "| weak | 0/1 | 0% |" in text
    assert "| offline | - | - |" in text
    assert "| strong | 1 | 0 | 0 | 0 | 1 |" in text
    assert "| budget | total | 1 |" in text
    assert text.index("| strong") < text.index("| weak")
    assert report([]) == "No results yet.\n"


def test_cli_bench(monkeypatch, tmp_path, capsys):
    monkeypatch.setattr(
        "altr.cli._agent",
        lambda args, model, out_dir: _agent_for(TASKS["budget"], GOOD["budget"], out_dir),
    )
    out = tmp_path / "r"
    assert main(["bench", "--model", "org/m", "--task", "budget", "--trials", "1", "--out", str(out)]) == 0
    assert "| org/m | 1/1 | 100% |" in (out / "report.md").read_text()
    assert (out / "files" / "org_m" / "budget" / "1" / "budget.xlsx").is_file()
