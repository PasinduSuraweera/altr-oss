"""Command-line entry points.

    altr make "Create a pitch deck about solar drones"
    altr make --recipe pitch-deck "solar drones"
    altr render presentation examples/pitch.json
    altr bench --model openai/gpt-oss-120b
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

from openai import APIError, APIStatusError
from pydantic import ValidationError

from .agent import DEFAULT_MODEL, GROQ_BASE_URL, OfficeAgent
from .bench import TASKS, load_results, report, run_benchmark, write_report
from .pdf import to_pdf
from .recipes import RECIPES, get_recipe
from .renderers import render_document, render_presentation, render_spreadsheet
from .schemas import DocumentSpec, PresentationSpec, SpreadsheetSpec
from .theme import Theme

_RENDERERS = {
    "document": (DocumentSpec, render_document),
    "spreadsheet": (SpreadsheetSpec, render_spreadsheet),
    "presentation": (PresentationSpec, render_presentation),
}


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        prog="altr",
        description="Office document skills (docx/xlsx/pptx) for open-weight models.",
    )
    sub = parser.add_subparsers(dest="command", required=True)

    make = sub.add_parser("make", help="ask a model to create documents from a prompt")
    make.add_argument(
        "prompt", nargs="?", default=None,
        help="what to create, in plain language; with --recipe, the topic",
    )
    make.add_argument(
        "--recipe", default=None, metavar="NAME",
        help="start from a reusable prompt: a name from 'altr recipes', or a text file",
    )
    make.add_argument(
        "--var", action="append", default=[], metavar="NAME=VALUE",
        help="fill in a recipe variable (repeatable)",
    )
    make.add_argument("--model", default=DEFAULT_MODEL)
    _add_model_options(make)
    make.add_argument("--out", default="output", help="output directory (default: ./output)")
    _add_template_options(make)
    _add_theme_options(make)
    make.add_argument("--pdf", action="store_true", help="also export each file to PDF (needs LibreOffice)")

    mcp = sub.add_parser("mcp", help="serve the document tools over MCP (stdio)")
    mcp.add_argument("--out", default="output", help="output directory (default: ./output)")
    _add_template_options(mcp)
    _add_theme_options(mcp)

    render = sub.add_parser("render", help="render a JSON spec to a file, no model involved")
    render.add_argument("type", choices=sorted(_RENDERERS))
    render.add_argument("spec", help="path to a JSON spec file")
    render.add_argument("--out", default="output", help="output directory (default: ./output)")
    render.add_argument("--template", default=None, help="template .docx/.pptx for brand styling")
    _add_theme_options(render)
    render.add_argument("--pdf", action="store_true", help="also export to PDF (needs LibreOffice)")

    recipes = sub.add_parser("recipes", help="list the built-in recipes, or show one")
    recipes.add_argument("name", nargs="?", default=None, help="show this recipe's prompt")

    bench = sub.add_parser(
        "bench", help="measure how reliably models handle document tasks"
    )
    bench.add_argument(
        "--model", action="append", dest="models", metavar="MODEL",
        help=f"model to test (repeatable; default: {DEFAULT_MODEL})",
    )
    bench.add_argument(
        "--task", action="append", dest="tasks", choices=sorted(TASKS), metavar="TASK",
        help=f"run only this task (repeatable): {', '.join(TASKS)}",
    )
    bench.add_argument("--trials", type=int, default=3, help="runs per model and task (default: 3)")
    bench.add_argument(
        "--first-trial", type=int, default=1, metavar="N",
        help="number trials from N, to split them across machines",
    )
    bench.add_argument("--out", default="bench-results", help="results directory (default: ./bench-results)")
    _add_model_options(bench)

    args = parser.parse_args(argv)

    if args.command == "render":
        return _render(args)
    if args.command == "mcp":
        return _mcp(args)
    if args.command == "recipes":
        return _recipes(args)
    if args.command == "bench":
        return _bench(args)
    return _make(args)


def _add_model_options(parser: argparse.ArgumentParser) -> None:
    parser.add_argument("--base-url", default=GROQ_BASE_URL, help="any OpenAI-compatible endpoint")
    parser.add_argument("--api-key", default=None, help="defaults to $GROQ_API_KEY / $OPENAI_API_KEY")
    parser.add_argument("--max-rounds", type=int, default=8)
    parser.add_argument("--temperature", type=float, default=0.3)
    parser.add_argument(
        "--tools", choices=["auto", "all", "create"], default="auto",
        help="which tool schemas to send the model: 'auto' adds the edit "
        "tools only for edit-shaped prompts (saves tokens on tight tiers); "
        "'all' always sends everything - use this on paid tiers",
    )
    parser.add_argument(
        "--max-completion-tokens", type=int, default=None,
        help="cap the model's output tokens; also shrinks the request budget "
        "some providers count against per-minute limits (try 2500 on Groq's "
        "free tier for long documents)",
    )
    parser.add_argument(
        "--reasoning-effort", default=None, metavar="LEVEL",
        help="how long a reasoning model thinks, where the endpoint supports it: "
        "low, medium, high, or none (Ollama)",
    )
    parser.add_argument(
        "--timeout", type=float, default=None, metavar="SECONDS",
        help="how long to wait for one model reply (default: 600); raise it for "
        "local models on a CPU",
    )


def _add_template_options(parser: argparse.ArgumentParser) -> None:
    parser.add_argument("--docx-template", default=None, help="template .docx for brand styling")
    parser.add_argument("--pptx-template", default=None, help="template .pptx for brand styling")


def _add_theme_options(parser: argparse.ArgumentParser) -> None:
    parser.add_argument(
        "--accent", default=None, metavar="HEX",
        help="accent color for headings, header rows, and charts, e.g. '#0F766E'",
    )
    parser.add_argument(
        "--palette", default=None, metavar="HEX,HEX,...",
        help="chart colors in series order, e.g. '#0F766E,#F59E0B,#6366F1'",
    )


def _theme(args: argparse.Namespace) -> Theme:
    colors = {}
    if args.accent:
        colors["accent"] = args.accent
    if args.palette:
        colors["series"] = [c for c in args.palette.split(",") if c.strip()]
    try:
        return Theme(**colors)
    except ValidationError as e:
        raise ValueError(e.errors()[0]["msg"].removeprefix("Value error, ")) from e


def _agent(args: argparse.Namespace, model: str, out_dir: str | Path, **options) -> OfficeAgent:
    return OfficeAgent(
        model=model,
        base_url=args.base_url,
        api_key=args.api_key,
        out_dir=out_dir,
        max_rounds=args.max_rounds,
        temperature=args.temperature,
        max_completion_tokens=args.max_completion_tokens,
        tools=args.tools,
        reasoning_effort=args.reasoning_effort,
        timeout=args.timeout,
        **options,
    )


def _recipes(args: argparse.Namespace) -> int:
    if args.name is None:
        width = max(map(len, RECIPES))
        for recipe in RECIPES.values():
            print(f"{recipe.name:<{width}}  {recipe.description}")
        return 0
    try:
        recipe = get_recipe(args.name)
    except ValueError as e:
        print(f"altr: {e}", file=sys.stderr)
        return 2
    print(recipe.prompt)
    for name in recipe.variables:
        default = recipe.defaults.get(name)
        print(f"\n{name}: " + (f"defaults to {default!r}" if default else "required"), end="")
    print()
    return 0


def _bench(args: argparse.Namespace) -> int:
    models = args.models or [DEFAULT_MODEL]
    try:
        _agent(args, models[0], args.out)  # fail on a missing key before starting
    except ValueError as e:
        print(f"altr: {e}", file=sys.stderr)
        return 2
    results = run_benchmark(
        models,
        lambda model, out_dir: _agent(args, model, out_dir),
        args.out,
        tasks=args.tasks,
        trials=args.trials,
        first_trial=args.first_trial,
    )
    print()
    print(report(load_results(results)))
    print(f"created {write_report(results)}")
    return 0


def _prompt(args: argparse.Namespace) -> str:
    """The prompt to send: as typed, or built from a recipe."""
    if not args.recipe:
        if args.var:
            raise ValueError("--var only works together with --recipe")
        if not args.prompt:
            raise ValueError("say what to create, or pick a --recipe")
        return args.prompt
    values = {}
    for pair in args.var:
        name, separator, value = pair.partition("=")
        if not separator:
            raise ValueError(f"--var takes NAME=VALUE, not {pair!r}")
        values[name.strip()] = value.strip()
    if args.prompt:
        values["topic"] = args.prompt
    return get_recipe(args.recipe).render(**values)


def _mcp(args: argparse.Namespace) -> int:
    try:
        from .mcp_server import serve
    except ImportError as e:
        print(f"altr: {e}", file=sys.stderr)
        return 2
    templates = {}
    if args.docx_template:
        templates["docx"] = Path(args.docx_template)
    if args.pptx_template:
        templates["pptx"] = Path(args.pptx_template)
    try:
        theme = _theme(args)
    except ValueError as e:
        print(f"altr: {e}", file=sys.stderr)
        return 2
    serve(args.out, templates, theme)
    return 0


def _render(args: argparse.Namespace) -> int:
    spec_cls, render_fn = _RENDERERS[args.type]
    spec = spec_cls.model_validate(json.loads(Path(args.spec).read_text(encoding="utf-8")))
    try:
        theme = _theme(args)
    except ValueError as e:
        print(f"altr: {e}", file=sys.stderr)
        return 2
    if args.type == "spreadsheet":
        if args.template:
            print("altr: --template is not supported for spreadsheets", file=sys.stderr)
            return 2
        path = render_fn(spec, Path(args.out), theme=theme)
    else:
        template = Path(args.template) if args.template else None
        path = render_fn(spec, Path(args.out), template=template, theme=theme)
    print(f"created {path}")
    if args.pdf:
        print(f"created {to_pdf(path)}")
    return 0


def _make(args: argparse.Namespace) -> int:
    try:
        prompt = _prompt(args)
        agent = _agent(
            args,
            args.model,
            args.out,
            docx_template=args.docx_template,
            pptx_template=args.pptx_template,
            theme=_theme(args),
        )
    except ValueError as e:
        print(f"altr: {e}", file=sys.stderr)
        return 2

    try:
        result = agent.run(prompt)
    except APIError as e:
        print(f"altr: the API rejected the request: {_api_error_message(e)}", file=sys.stderr)
        if _is_too_large(e):
            print(
                "altr: the request exceeds your tier's per-minute token limit and "
                "waiting will not help. Try --max-completion-tokens 2500, a shorter "
                "prompt, or a higher tier.",
                file=sys.stderr,
            )
        return 1
    for path in result.files:
        print(f"created {path}")
        if args.pdf:
            print(f"created {to_pdf(path)}")
    if result.reply:
        print(result.reply)
    if not result.files:
        print("altr: the model created no files", file=sys.stderr)
        return 1
    return 0


def _api_error_message(error: APIError) -> str:
    body = getattr(error, "body", None)
    if isinstance(body, dict):
        inner = body.get("error", body)
        if isinstance(inner, dict) and inner.get("message"):
            return str(inner["message"])
    return str(error)


def _is_too_large(error: APIError) -> bool:
    """A 413 'request too large for TPM' can never succeed by waiting."""
    return isinstance(error, APIStatusError) and error.response.status_code == 413


if __name__ == "__main__":
    sys.exit(main())
