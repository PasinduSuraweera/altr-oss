"""Reliability benchmark: which models can handle real document tasks?

Each task is a prompt plus checks that open the resulting file and test it.
No model grades another, so the same file always gets the same score. Sampling
is random, though, so every task runs several times per model.

    altr bench --model openai/gpt-oss-120b --model openai/gpt-oss-20b

Trials are appended to results.jsonl as they finish. An interrupted run picks
up where it stopped, and `write_report` turns the file into markdown tables.
"""

from __future__ import annotations

import json
import re
import statistics
import time
from collections import Counter
from collections.abc import Callable, Iterable
from dataclasses import dataclass
from pathlib import Path

from docx import Document
from openpyxl import load_workbook
from openpyxl.utils import range_boundaries
from pptx import Presentation
from pptx.enum.chart import XL_CHART_TYPE

from .agent import OfficeAgent
from .editors import read_office
from .renderers import render_document, render_spreadsheet
from .schemas import DocumentSpec, SpreadsheetSpec

# Outcomes, from best to worst understood:
PASS = "pass"  # the file met every check
FAILED_CHECKS = "failed_checks"  # a readable file, but not what was asked for
NO_FILE = "no_file"  # the model never produced the file
UNREADABLE = "unreadable"  # the file would not open
API_ERROR = "api_error"  # the endpoint failed; says nothing about the model
STATUSES = (PASS, FAILED_CHECKS, NO_FILE, UNREADABLE, API_ERROR)

Checks = dict[str, bool]


@dataclass(frozen=True)
class Task:
    id: str
    description: str
    filename: str
    prompt: str  # {path} becomes the file's location
    check: Callable[[Path], Checks]
    seed: Callable[[Path], object] | None = None  # writes the file to edit


# --- creating files -----------------------------------------------------------


def _check_report(path: Path) -> Checks:
    doc = Document(str(path))
    headings = [
        p.text.strip().lower() for p in doc.paragraphs if p.style.name.startswith("Heading")
    ]
    wanted = ("background", "findings", "recommendations")
    found = [h for h in headings if h in wanted]
    listed = [p for p in doc.paragraphs if p.style.name.startswith("List")]
    return {
        "headings in order": found == list(wanted),
        "table with 4 rows of data": any(len(t.rows) == 5 for t in doc.tables),
        "list with 3 items": len(listed) >= 3,
        "no leaked markdown": not any("**" in p.text for p in doc.paragraphs),
    }


def _check_page_setup(path: Path) -> Checks:
    setup = read_office(path).get("page_setup", {})
    return {
        "header": setup.get("header") == "Acme Internal",
        "page numbers": setup.get("page_numbers") is True,
        "watermark": setup.get("watermark", "").upper() == "DRAFT",
    }


_COSTS = {"Hosting": 320, "Licenses": 150, "Support": 90, "Training": 210}


def _cost_rows(ws) -> dict[str, tuple[int, int]]:
    """Item -> (row, column) of its amount."""
    found = {}
    for row in ws.iter_rows():
        labels = [c for c in row if c.value in _COSTS]
        amounts = [c for c in row if c.value == _COSTS.get(labels[0].value)] if labels else []
        if amounts:
            found[labels[0].value] = (amounts[0].row, amounts[0].column)
    return found


def _sums(formula, cells: Iterable[tuple[int, int]]) -> bool:
    """Whether a formula is a SUM or an addition covering exactly these cells."""
    if not isinstance(formula, str) or not formula.startswith("="):
        return False
    covered = set()
    for ref in re.findall(r"\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?", formula.upper()):
        min_col, min_row, max_col, max_row = range_boundaries(ref.replace("$", ""))
        covered |= {
            (row, col)
            for row in range(min_row, max_row + 1)
            for col in range(min_col, max_col + 1)
        }
    return covered == set(cells) and ("SUM(" in formula.upper() or "+" in formula)


def _has_total(ws, cells: Iterable[tuple[int, int]]) -> bool:
    cells = set(cells)
    return bool(cells) and any(
        _sums(cell.value, cells) for row in ws.iter_rows() for cell in row
    )


def _check_budget(path: Path) -> Checks:
    ws = load_workbook(str(path)).worksheets[0]
    costs = _cost_rows(ws)
    return {
        "every amount": len(costs) == len(_COSTS),
        "total is a formula over the items": _has_total(ws, costs.values()),
        "currency format": bool(costs)
        and all("$" in ws.cell(*cell).number_format for cell in costs.values()),
    }


def _chart_rows(ws) -> list[tuple[int, int]]:
    """First and last row each chart series plots."""
    spans = []
    for chart in ws._charts:
        for series in chart.series:
            ref = series.val.numRef.f.rpartition("!")[2].replace("$", "")
            _, first, _, last = range_boundaries(ref)
            spans.append((first, last))
    return spans


def _check_sheet_chart(path: Path) -> Checks:
    ws = load_workbook(str(path)).worksheets[0]
    rows = [row for row, _ in _cost_rows(ws).values()]
    expected = (min(rows), max(rows)) if rows else None
    spans = _chart_rows(ws)
    titled = [c for c in ws._charts if getattr(c, "y_axis", None) and c.y_axis.title]
    return {
        "one chart": len(ws._charts) == 1,
        "plots the items and not the total": bool(spans)
        and all(span == expected for span in spans),
        "value axis title": bool(titled),
    }


def _check_deck(path: Path) -> Checks:
    slides = list(Presentation(str(path)).slides)
    content = slides[1:]
    bullets = [
        sum(1 for p in s.placeholders[1].text_frame.paragraphs if p.text.strip())
        if len(s.placeholders) > 1
        else 0
        for s in content
    ]
    return {
        "5 slides": len(slides) == 5,
        "opens with a title slide": bool(slides)
        and slides[0].slide_layout.name == "Title Slide",
        "3 bullets per content slide": bool(bullets) and all(n >= 3 for n in bullets),
        "speaker notes on content slides": bool(content)
        and all(
            s.has_notes_slide and s.notes_slide.notes_text_frame.text.strip()
            for s in content
        ),
    }


def _check_slide_chart(path: Path) -> Checks:
    charts = [
        shape.chart
        for slide in Presentation(str(path)).slides
        for shape in slide.shapes
        if shape.has_chart
    ]
    plots = [chart.plots[0] for chart in charts]
    return {
        "one chart": len(charts) == 1,
        "line chart": any(
            c.chart_type in (XL_CHART_TYPE.LINE, XL_CHART_TYPE.LINE_MARKERS) for c in charts
        ),
        "exact data": any(
            [str(c) for c in plot.categories] == ["Q1", "Q2", "Q3", "Q4"]
            and [list(s.values) for s in plot.series] == [[120, 180, 260, 410]]
            for plot in plots
        ),
    }


# --- editing files ------------------------------------------------------------


def _seed_plan(path: Path) -> None:
    spec = {
        "filename": path.name,
        "title": "Project Falcon Plan",
        "blocks": [
            {"type": "heading", "level": 1, "text": "Overview"},
            {"type": "paragraph", "text": "Project Falcon starts in March."},
            {"type": "heading", "level": 1, "text": "Budget"},
            {"type": "paragraph", "text": "Falcon has a budget of $40,000."},
        ],
    }
    render_document(DocumentSpec.model_validate(spec), path.parent)


def _check_plan(path: Path) -> Checks:
    paragraphs = Document(str(path)).paragraphs
    text = "\n".join(p.text for p in paragraphs)
    headings = [
        p.text.strip().lower() for p in paragraphs if p.style.name.startswith("Heading")
    ]
    return {
        "renamed everywhere": "Falcon" not in text and text.count("Condor") >= 3,
        "Risks section between the others": headings == ["overview", "risks", "budget"],
        "rest untouched": "Project Condor starts in March." in text
        and "Condor has a budget of $40,000." in text,
    }


def _seed_costs(path: Path) -> None:
    rows = [[item, cost] for item, cost in _COSTS.items() if item != "Training"]
    spec = {
        "filename": path.name,
        "sheets": [
            {
                "name": "Costs",
                "columns": [
                    {"header": "Item"}, {"header": "Cost", "number_format": "$#,##0"}
                ],
                "rows": [*rows, ["Total", "=SUM(B2:B4)"]],
                "charts": [{"kind": "bar", "title": "Costs"}],
            }
        ],
    }
    render_spreadsheet(SpreadsheetSpec.model_validate(spec), path.parent)


def _check_costs(path: Path) -> Checks:
    ws = load_workbook(str(path))["Costs"]
    costs = _cost_rows(ws)
    labels = [row[0].value for row in ws.iter_rows() if row[0].value]
    return {
        "row added above the total": labels
        == ["Item", "Hosting", "Licenses", "Support", "Training", "Total"],
        "total includes it": _has_total(ws, costs.values()),
        "chart kept": len(ws._charts) == 1,
    }


_COST_TEXT = ", ".join(f"{item} {cost}" for item, cost in _COSTS.items())

TASKS: dict[str, Task] = {
    task.id: task
    for task in (
        Task(
            "report",
            "Word report with set headings, a table, and a list",
            "report.docx",
            "Write a Word report about remote work, saved as report.docx. Use exactly "
            "three headings, in this order: Background, Findings, Recommendations. "
            "Under Findings include a table with a header row and exactly 4 rows of "
            "data. Under Recommendations include a bullet list of at least 3 items.",
            _check_report,
        ),
        Task(
            "page-setup",
            "Word header, page numbers, and watermark",
            "policy.docx",
            "Write a one-page Word travel policy, saved as policy.docx. The page "
            "header must read 'Acme Internal', the footer must show page numbers, and "
            "the pages must be watermarked DRAFT.",
            _check_page_setup,
        ),
        Task(
            "budget",
            "Excel table with currency formats and a formula total",
            "budget.xlsx",
            f"Make an Excel budget saved as budget.xlsx with one row per item: "
            f"{_COST_TEXT}. Show the amounts in dollars using a number format, and add "
            "a Total row that uses a formula.",
            _check_budget,
        ),
        Task(
            "sheet-chart",
            "Excel chart that leaves out the total row",
            "costs.xlsx",
            f"Make an Excel file saved as costs.xlsx with one row per item: "
            f"{_COST_TEXT}, then a Total row with a formula. Add one bar chart of the "
            "items, without the total, and title its value axis 'USD'.",
            _check_sheet_chart,
        ),
        Task(
            "deck",
            "PowerPoint outline with bullets and speaker notes",
            "deck.pptx",
            "Create a PowerPoint deck about home composting, saved as deck.pptx, with "
            "exactly 5 slides: a title slide, then 4 bullet slides with at least 3 "
            "bullets each. Give each bullet slide speaker notes.",
            _check_deck,
        ),
        Task(
            "slide-chart",
            "PowerPoint line chart with exact values",
            "growth.pptx",
            "Create a PowerPoint deck saved as growth.pptx with a title slide and one "
            "line chart slide. The chart has a single series, Users: Q1 120, Q2 180, "
            "Q3 260, Q4 410.",
            _check_slide_chart,
        ),
        Task(
            "edit-document",
            "Word rename plus a section inserted in the middle",
            "plan.docx",
            "In {path}, rename Falcon to Condor everywhere, and add a Risks section "
            "with a heading and two bullets between Overview and Budget. Leave "
            "everything else as it is.",
            _check_plan,
            _seed_plan,
        ),
        Task(
            "edit-spreadsheet",
            "Excel row inserted above a total, chart kept",
            "costs.xlsx",
            "In {path}, add a row for Training with a cost of 210 directly above the "
            "Total row, and make sure the total includes it. Keep the chart.",
            _check_costs,
            _seed_costs,
        ),
    )
}


# --- running ------------------------------------------------------------------


def run_trial(agent: OfficeAgent, task: Task) -> dict:
    """Run one task once in the agent's output directory and score the file."""
    agent.out_dir.mkdir(parents=True, exist_ok=True)
    path = agent.out_dir / task.filename
    path.unlink(missing_ok=True)
    if task.seed:
        task.seed(path)
    untouched = path.read_bytes() if task.seed else None

    record = {"status": None, "checks": {}, "rounds": 0, "tool_errors": [], "error": None}
    started = time.monotonic()
    try:
        result = agent.run(task.prompt.replace("{path}", str(path)))
    except Exception as e:  # any provider failure; keep the other trials going
        record |= {"status": API_ERROR, "error": f"{type(e).__name__}: {e}"[:400]}
        return record
    finally:
        record["seconds"] = round(time.monotonic() - started, 2)
    transcript = agent.out_dir / "transcript.json"
    transcript.write_text(json.dumps(result.messages[1:], indent=1), encoding="utf-8")
    record |= {"rounds": result.rounds, "tool_errors": [e[:400] for e in result.errors]}

    if not path.is_file() or path.read_bytes() == untouched:
        record["status"] = NO_FILE
        return record
    try:
        record["checks"] = {name: bool(ok) for name, ok in task.check(path).items()}
    except Exception as e:
        record |= {"status": UNREADABLE, "error": f"{type(e).__name__}: {e}"[:400]}
        return record
    record["status"] = PASS if all(record["checks"].values()) else FAILED_CHECKS
    return record


def run_benchmark(
    models: list[str],
    make_agent: Callable[[str, Path], OfficeAgent],
    out_dir: str | Path,
    tasks: Iterable[str] | None = None,
    trials: int = 3,
    first_trial: int = 1,
    log: Callable[[str], None] = print,
) -> Path:
    """Run every task `trials` times per model; returns the results file.

    `make_agent(model, out_dir)` builds the agent for one trial. Trials already
    in the results file are skipped, except those lost to API errors. To split
    trials across machines, give each a different `first_trial`.
    """
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    results = out_dir / "results.jsonl"
    done = {
        (r["model"], r["task"], r["trial"])
        for r in load_results(results)
        if r["status"] != API_ERROR
    }
    chosen = [TASKS[name] for name in (tasks or TASKS)]
    with results.open("a", encoding="utf-8") as f:
        for model in models:
            folder = re.sub(r"[^\w.-]+", "_", model)
            for task in chosen:
                for trial in range(first_trial, first_trial + trials):
                    if (model, task.id, trial) in done:
                        continue
                    trial_dir = out_dir / "files" / folder / task.id / str(trial)
                    record = run_trial(make_agent(model, trial_dir), task)
                    record = {"model": model, "task": task.id, "trial": trial, **record}
                    f.write(json.dumps(record) + "\n")
                    f.flush()  # a paid-for trial is never lost to a crash
                    log(f"{model}  {task.id} #{trial}: {record['status']}")
    return results


def load_results(path: Path) -> list[dict]:
    """The latest record of each trial."""
    if not path.is_file():
        return []
    latest = {}
    for line in path.read_text(encoding="utf-8").splitlines():
        try:
            record = json.loads(line)
        except json.JSONDecodeError:
            continue  # cut short when the run was interrupted
        latest[record["model"], record["task"], record["trial"]] = record
    return list(latest.values())


# --- reporting ----------------------------------------------------------------


def report(records: list[dict]) -> str:
    """Markdown tables: pass rates, why trials failed, and what they cost.

    Trials lost to API errors are counted but left out of the pass rates.
    """
    if not records:
        return "No results yet.\n"
    scored = [r for r in records if r["status"] != API_ERROR]
    task_ids = [t for t in TASKS if any(r["task"] == t for r in records)]

    def of(model: str, task: str | None = None, rows: list[dict] = scored) -> list[dict]:
        return [r for r in rows if r["model"] == model and task in (None, r["task"])]

    def pass_rate(rows: list[dict]) -> float:
        return sum(r["status"] == PASS for r in rows) / len(rows) if rows else -1.0

    def fraction(rows: list[dict]) -> str:
        return f"{sum(r['status'] == PASS for r in rows)}/{len(rows)}" if rows else "-"

    models = sorted(
        {r["model"] for r in records}, key=lambda m: (-pass_rate(of(m)), m)
    )
    passes = [
        [
            m,
            *(fraction(of(m, t)) for t in task_ids),
            f"{pass_rate(of(m)):.0%}" if of(m) else "-",
        ]
        for m in models
    ]
    outcomes = []
    for m in models:
        counts = Counter(r["status"] for r in of(m, rows=records))
        outcomes.append([m, *(str(counts[s]) for s in STATUSES)])
    effort = [
        [
            m,
            f"{statistics.median(r['seconds'] for r in of(m)):.1f}",
            f"{statistics.mean(r['rounds'] for r in of(m)):.1f}",
            f"{statistics.mean(len(r['tool_errors']) for r in of(m)):.1f}",
        ]
        for m in models
        if of(m)
    ]
    missed = Counter(
        (r["task"], name) for r in scored for name, ok in r["checks"].items() if not ok
    )
    sections = [
        "## Passed trials\n\n" + _table(["Model", *task_ids, "Overall"], passes),
        "## Outcomes\n\n" + _table(["Model", *STATUSES], outcomes),
    ]
    if effort:
        sections.append(
            "## Effort per trial\n\n"
            + _table(["Model", "Median seconds", "Model calls", "Tool errors"], effort)
        )
    if missed:
        sections.append(
            "## Most missed checks\n\n"
            + _table(
                ["Task", "Check", "Missed"],
                [[task, name, str(n)] for (task, name), n in missed.most_common(10)],
            )
        )
    return "\n\n".join(sections) + "\n"


def _table(headers: list[str], rows: list[list[str]]) -> str:
    lines = [headers, ["---"] * len(headers), *rows]
    return "\n".join("| " + " | ".join(cells) + " |" for cells in lines)


def write_report(results: Path) -> Path:
    path = results.with_name("report.md")
    path.write_text(report(load_results(results)), encoding="utf-8")
    return path
