"""Tool-call definitions and dispatch.

`get_tools()` returns OpenAI-format tool definitions you can pass straight to
any chat-completions endpoint (Groq, Ollama, vLLM, ...). `dispatch()` executes
a tool call the model made and returns a JSON-safe result dict - errors are
returned rather than raised, so the model can read them and self-correct.
"""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any, Callable, NamedTuple

from openpyxl import load_workbook
from pydantic import BaseModel

from . import editors
from .renderers import render_document, render_presentation, render_spreadsheet
from .repair import InvalidArguments, validate
from .rows import short_totals
from .schemas import (
    DocumentSpec,
    EditDocumentSpec,
    EditPresentationSpec,
    EditSpreadsheetSpec,
    PresentationSpec,
    ReadFileSpec,
    SpreadsheetSpec,
)
from .theme import DEFAULT_THEME, Theme


class _Context(NamedTuple):
    """What the caller configured, as opposed to what the model sent."""

    out_dir: Path
    templates: dict[str, Path]
    theme: Theme


class _Tool(NamedTuple):
    spec_cls: type[BaseModel]
    description: str
    handler: Callable[[BaseModel, _Context], dict[str, Any]]


def _create(render, template_key: str):
    def handler(spec, context: _Context) -> dict[str, Any]:
        path = render(
            spec,
            context.out_dir,
            template=context.templates.get(template_key),
            theme=context.theme,
        )
        return {"ok": True, "file": str(path)}

    return handler


def _create_spreadsheet(spec, context: _Context) -> dict[str, Any]:
    path = render_spreadsheet(spec, context.out_dir, theme=context.theme)
    outcome = {"ok": True, "file": str(path)}
    if warnings := short_totals(load_workbook(str(path))):
        outcome["warning"] = " ".join(warnings)
    return outcome


def _read(spec, context: _Context) -> dict[str, Any]:
    path = editors.resolve_existing(spec.path, context.out_dir)
    return {"ok": True, "content": editors.read_office(path)}


def _edit(edit_fn):
    def handler(spec, context: _Context) -> dict[str, Any]:
        path = editors.resolve_existing(spec.path, context.out_dir)
        return edit_fn(spec, path, theme=context.theme)

    return handler


def _edit_presentation(spec, context: _Context) -> dict[str, Any]:
    path = editors.resolve_existing(spec.path, context.out_dir)
    # Decks built from a brand template keep the template's own look.
    styled = "pptx" not in context.templates
    return editors.edit_presentation(spec, path, theme=context.theme, styled=styled)


_REGISTRY: dict[str, _Tool] = {
    "create_document": _Tool(
        DocumentSpec,
        "Create a Word document (.docx) from ordered content blocks: headings, "
        "paragraphs, nested bullet/numbered lists, quotes, tables, images, "
        "markdown, and page breaks. Optional header, footer, page numbers, and "
        "watermark.",
        _create(render_document, "docx"),
    ),
    "create_spreadsheet": _Tool(
        SpreadsheetSpec,
        "Create an Excel workbook (.xlsx) with one or more worksheets. Supports "
        "bold header rows, number formats, column widths, frozen headers, formulas "
        "(string cells starting with '='), and bar/line/pie charts of the sheet's "
        "data.",
        _create_spreadsheet,
    ),
    "create_presentation": _Tool(
        PresentationSpec,
        "Create a PowerPoint deck (.pptx) from slides: a title slide, section "
        "dividers, bulleted content slides, chart slides, and image slides, "
        "with optional speaker notes.",
        _create(render_presentation, "pptx"),
    ),
    "read_office_file": _Tool(
        ReadFileSpec,
        "Inspect an existing .docx/.xlsx/.pptx: returns its paragraphs, sheet "
        "data by Excel row number, or slides with the indexes the edit tools use. "
        "Always read a file before editing it.",
        _read,
    ),
    "edit_document": _Tool(
        EditDocumentSpec,
        "Edit an existing Word document in place: append or insert content "
        "blocks, find/replace text, rewrite, restyle, or delete a paragraph, "
        "change a table's cells and rows, or set the header, footer, page "
        "numbers, and watermark. Take indexes from read_office_file.",
        _edit(editors.edit_document),
    ),
    "edit_spreadsheet": _Tool(
        EditSpreadsheetSpec,
        "Edit an existing Excel workbook in place: set cells by A1 reference "
        "(formulas allowed), append, insert, or delete rows, format cells, add "
        "a chart, or add a new worksheet. Existing charts are kept.",
        _edit(editors.edit_spreadsheet),
    ),
    "edit_presentation": _Tool(
        EditPresentationSpec,
        "Edit an existing PowerPoint deck in place: append, insert, or delete "
        "slides, retitle a slide, replace its bullets, restyle its text, or "
        "find/replace text across slides. Take indexes from read_office_file.",
        _edit_presentation,
    ),
}


def _schema(spec_cls: type[BaseModel]) -> dict[str, Any]:
    return _slim(spec_cls.model_json_schema())


def _slim(node):
    """Drop schema annotations that tell the model nothing - schemas are prompt
    tokens on every request. That is pydantic's auto-generated titles, null
    defaults, defaults of constants, and union discriminators (the constants
    already identify each member). Property entries NAMED 'title' (dict values)
    are untouched."""
    if isinstance(node, list):
        return [_slim(v) for v in node]
    if not isinstance(node, dict):
        return node
    return {
        k: _slim(v)
        for k, v in node.items()
        if not (
            (k == "title" and isinstance(v, str))
            or (k == "default" and (v is None or "const" in node))
            or (k == "discriminator" and "propertyName" in v)
        )
    }


# A worked example goes into each tool's description. Some servers (Ollama among
# them) show certain models only the top level of a schema, so the description
# is the one place every model gets to see what goes inside a list.
_EXAMPLES: dict[str, dict[str, Any]] = {
    "create_document": {
        "filename": "guide.docx",
        "title": "Field Guide",
        "blocks": [
            {"type": "heading", "level": 1, "text": "Birds"},
            {"type": "paragraph", "text": "Seen in **May**."},
            {"type": "bullet_list", "items": ["Owls", {"text": "Barn owl", "level": 1}]},
            {"type": "table", "headers": ["Bird", "Count"], "rows": [["Robin", "12"]]},
        ],
    },
    "create_spreadsheet": {
        "filename": "sales.xlsx",
        "sheets": [
            {
                "name": "Sales",
                "columns": [
                    {"header": "Month"},
                    {"header": "Units", "number_format": "#,##0"},
                ],
                "rows": [["Jan", 40], ["Feb", 55], ["Total", "=SUM(B2:B3)"]],
                "charts": [{"kind": "line", "title": "Units", "x_title": "Month"}],
            }
        ],
    },
    "create_presentation": {
        "filename": "talk.pptx",
        "slides": [
            {"layout": "title", "title": "Birds", "subtitle": "A short tour"},
            {"layout": "bullets", "title": "Owls", "bullets": ["Quiet"], "notes": "Say hi."},
            {
                "layout": "chart",
                "title": "Sightings",
                "chart": {
                    "kind": "bar",
                    "categories": ["May", "June"],
                    "series": [{"name": "Owls", "values": [3, 5]}],
                },
            },
        ],
    },
    "edit_document": {
        "path": "guide.docx",
        "edits": [
            {"op": "replace_text", "find": "Robin", "replace": "Wren"},
            {
                "op": "insert_blocks",
                "index": 4,
                "position": "before",
                "blocks": [{"type": "paragraph", "text": "New text."}],
            },
        ],
    },
    "edit_spreadsheet": {
        "path": "sales.xlsx",
        "edits": [
            {"op": "set_cells", "sheet": "Sales", "cells": {"B2": 42}},
            {"op": "insert_rows", "sheet": "Sales", "before_row": 3, "rows": [["Mid", 9]]},
        ],
    },
    "edit_presentation": {
        "path": "talk.pptx",
        "edits": [
            {"op": "set_slide_title", "index": 0, "title": "Garden Birds"},
            {
                "op": "insert_slides",
                "before": 2,
                "slides": [{"title": "Wrens", "bullets": ["Loud"]}],
            },
        ],
    },
}


def _description(name: str) -> str:
    example = _EXAMPLES.get(name)
    text = _REGISTRY[name].description
    return f"{text} Example: {json.dumps(example)}" if example else text


def get_tools(names: list[str] | None = None) -> list[dict[str, Any]]:
    """OpenAI-format tool definitions for the document skills.

    Pass `names` to send a subset - schemas are prompt tokens, and slim
    payloads matter on tight per-minute token budgets.
    """
    return [
        {
            "type": "function",
            "function": {
                "name": name,
                "description": _description(name),
                "parameters": _schema(tool.spec_cls),
            },
        }
        for name, tool in _REGISTRY.items()
        if names is None or name in names
    ]


def get_tool_specs() -> list[tuple[str, str, dict[str, Any]]]:
    """(name, description, JSON schema) triples - handy for MCP servers."""
    return [
        (name, _description(name), _schema(tool.spec_cls))
        for name, tool in _REGISTRY.items()
    ]


def dispatch(
    name: str,
    arguments: str | dict[str, Any],
    out_dir: str | Path,
    templates: dict[str, Path] | None = None,
    theme: Theme = DEFAULT_THEME,
) -> dict[str, Any]:
    """Execute one tool call and return {"ok": True, ...} or an error dict.

    `templates` optionally maps 'docx'/'pptx' to a template file the renderer
    starts from, for brand styling. `theme` sets the colors of files made
    without a template.
    """
    tool = _REGISTRY.get(name)
    if tool is None:
        return {"ok": False, "error": f"unknown tool {name!r}"}

    if isinstance(arguments, str):
        try:
            arguments = json.loads(arguments)
        except json.JSONDecodeError as e:
            return {"ok": False, "error": f"arguments are not valid JSON: {e}"}

    try:
        spec, ignored = validate(tool.spec_cls, arguments)
    except InvalidArguments as e:
        return {"ok": False, "error": f"invalid arguments:\n{e}"}

    try:
        outcome = tool.handler(
            spec, _Context(Path(out_dir), templates or {}, theme)
        )
    except Exception as e:  # surface renderer/editor failures to the model
        return {"ok": False, "error": f"failed: {e}"}
    if ignored:
        notes = [outcome["warning"]] if "warning" in outcome else []
        notes.append(
            "These fields do not exist and had no effect. If the user needs what "
            "they were for, do it with the valid fields: " + "; ".join(ignored[:5])
        )
        outcome["warning"] = " ".join(notes)
    return outcome
