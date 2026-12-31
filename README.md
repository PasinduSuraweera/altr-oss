# altr

> Open source doc / excel / ppt skills for LLMs.

[![CI](https://github.com/PasinduSuraweera/altr-oss/actions/workflows/ci.yml/badge.svg)](https://github.com/PasinduSuraweera/altr-oss/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)
[![Python 3.10+](https://img.shields.io/badge/python-3.10%2B-blue)](pyproject.toml)

Claude has document skills. ChatGPT has them. **Open-weight models don't.**
Point `gpt-oss-120b` on Groq (or any model behind an OpenAI-compatible API) at
altr and it gains tools it can call to produce - and edit - real files:

| Tool                  | Output  | Good for                                                  |
| --------------------- | ------- | --------------------------------------------------------- |
| `create_document`     | `.docx` | reports, guides, letters, meeting notes                   |
| `create_spreadsheet`  | `.xlsx` | budgets, trackers, datasets - with formulas and charts    |
| `create_presentation` | `.pptx` | pitch decks, talks - with charts and speaker notes        |
| `read_office_file`    | -       | inspecting an existing file before editing                |
| `edit_document`       | `.docx` | inserting sections, editing tables, restyling, watermarks |
| `edit_spreadsheet`    | `.xlsx` | inserting rows, setting cells, formatting, adding charts  |
| `edit_presentation`   | `.pptx` | inserting and deleting slides, rewriting bullets          |

The model sends structured JSON through standard tool calling; altr
validates it (Pydantic) and renders it (`python-docx`, `openpyxl`,
`python-pptx`). Validation and renderer errors are fed back to the model so
it can correct itself - including server-side tool-call rejections from
strict endpoints like Groq, which are turned into feedback and retried
instead of crashing the run. No code execution, no sandboxes - the model can
only emit document content.

Output ships with a clean default theme - accent-colored headings, styled
tables and header rows, and charts drawn in a colorblind-safe palette - so
files look designed out of the box. [Change the colors](#themes-and-brand-templates)
or bring your own brand template.

## Install

```sh
pip install altr-oss
```

The PyPI distribution is `altr-oss`; the import and the CLI command are both
plain `altr`.

Or straight from the repo:

```sh
pip install git+https://github.com/PasinduSuraweera/altr-oss
```

## Quickstart (CLI)

```sh
export GROQ_API_KEY=gsk_...

altr make "Create a 6-slide pitch deck for a solar-powered drone startup"
altr make "Make a 12-month SaaS budget spreadsheet with formula totals"
altr make "Write a 2-page onboarding doc for new backend engineers"
```

Files land in `./output`. Works with any OpenAI-compatible server:

```sh
# Groq (default)
altr make "..." --model openai/gpt-oss-120b

# Ollama, fully local
altr make "..." --base-url http://localhost:11434/v1 --model ministral-3:8b --api-key ollama

# vLLM / LM Studio / anything else that speaks chat completions
altr make "..." --base-url http://localhost:8000/v1 --model my-model
```

**On Ollama, raise the context window first**: set `OLLAMA_CONTEXT_LENGTH=16384`
before `ollama serve`. A small default can cut off the tool definitions, and the
model then has to guess the format. On a slow machine, also pass
`--timeout 1800` so long replies aren't abandoned after 10 minutes.
[These models](#which-models-work) handle altr's tools well.

Generation runs at `--temperature 0.3` by default - tool arguments are
structured output, and sampling cooler makes small models dramatically more
reliable at producing complete, schema-correct documents.

Transient rate limits (429) are waited out and retried automatically. For
long documents on Groq's free tier, add `--max-completion-tokens 2500` -
Groq counts the expected output against your per-minute token budget up
front, so uncapped long-document requests are rejected as too large.

By default (`--tools auto`) the edit tools are only sent when your prompt
looks like an edit, and only for the kind of file it mentions, to keep requests
small on tight free tiers. On a paid tier, pass `--tools all` so the model
always sees every tool regardless of how you phrase the request.

### Recipes

For documents you make over and over, start from a recipe instead of writing
the prompt yourself:

```sh
altr recipes                                    # list them
altr recipes pitch-deck                         # show the prompt and its variables

altr make --recipe pitch-deck "solar-powered drones"
altr make --recipe pitch-deck --var slides=6 "solar-powered drones"
```

Built in: `report`, `proposal`, `meeting-minutes`, `sop`, `budget`,
`project-tracker`, `invoice`, `pitch-deck`, `status-update`, and `lesson`. Any
text file with `{placeholders}` works too:

```sh
altr make --recipe weekly.txt --var team=Platform "the week of 4 May"
```

The quoted text fills in `{topic}`; `--var` fills in the rest.

### Editing files

Name the file in your prompt:

```sh
altr make "In output/report.docx, rename Project Falcon to Condor everywhere \
           and insert a Risks section with two bullets before the Budget heading"

altr make "In output/budget.xlsx, add a Backups row above the total, \
           cost 75, and chart the result"
```

The model reads the file first (`read_office_file` gives it paragraph, table,
row, and slide positions), then applies validated edits in place:

- **Documents**: insert or append content anywhere, find/replace, rewrite,
  restyle, or delete paragraphs, change table cells and rows, and set the
  header, footer, page numbers, or watermark.
- **Spreadsheets**: set cells, append, insert, or delete rows, format cells, add
  charts, and add sheets. Formulas, totals, and charts follow when rows move.
- **Presentations**: insert, append, or delete slides, rewrite titles and
  bullets, restyle text, and find/replace.

Everything an edit doesn't touch stays put, including charts, images, and
shapes made in Excel. The exceptions are Excel's sparklines and slicers, which
are lost when a workbook is edited; the model is told so it can warn you.

If any edit in a call fails, the file is left as it was. Edits are restricted
to files under the working and output directories.

### Rendering without a model

Render a JSON spec directly (great for testing):

```sh
altr render presentation examples/pitch-deck.json
altr render spreadsheet examples/budget.json
altr render document examples/onboarding-doc.json
```

## Use it as a library

```python
from altr import OfficeAgent

agent = OfficeAgent(model="openai/gpt-oss-120b", out_dir="out")
result = agent.run("Create a quarterly report with a KPI table")
print(result.files)   # [PosixPath('out/quarterly-report.docx')]
print(result.reply)   # the model's final message
print(result.rounds)  # how many model calls it took
print(result.errors)  # tool-call errors the model had to correct
```

Recipes work here as well:

```python
from altr import get_recipe

agent.run(get_recipe("budget").render(topic="a food truck", period="2027"))
```

## Use it as a skill in your own agent

Already have an agent loop? Take just the tools:

```python
from altr import SYSTEM_PROMPT, get_tools, dispatch

response = client.chat.completions.create(
    model="openai/gpt-oss-120b",
    messages=[{"role": "system", "content": SYSTEM_PROMPT}, ...],
    tools=get_tools(),          # OpenAI-format tool definitions
)

for call in response.choices[0].message.tool_calls:
    result = dispatch(call.function.name, call.function.arguments, out_dir="out")
    # {"ok": True, "file": "out/report.docx"}  - or {"ok": False, "error": ...}
```

`dispatch` never raises on bad model output - validation and render errors come
back as data you can hand to the model for self-correction.

## Use it as an MCP server

Give Claude Desktop, Claude Code, Cursor, or any MCP client the same document
skills:

```sh
pip install "altr-oss[mcp]"
```

Claude Code:

```sh
claude mcp add altr -- altr mcp --out ~/Documents/altr
```

Claude Desktop / other clients (JSON config):

```json
{
  "mcpServers": {
    "altr": {
      "command": "altr",
      "args": ["mcp", "--out", "/path/for/generated/files"]
    }
  }
}
```

The server speaks stdio and exposes all seven tools, plus the built-in recipes
as MCP prompts. The template and theme options below work here too.

## What the model can express

- **Documents**: headings (9 levels), paragraphs with inline
  **bold**/*italic*/`code`, nested bullet and numbered lists, block quotes,
  styled tables with banded rows, images with captions, whole markdown blocks,
  page breaks, headers, footers, page numbers, and watermarks.
- **Spreadsheets**: multiple worksheets, styled header rows, number formats
  (currency, percent, dates), fitted column widths, frozen headers, live Excel
  formulas (`=SUM(B2:B10)`), a detected `Total` row set in bold, and
  bar/line/pie charts with axis titles, built from the sheet's data. If the
  model doesn't say which columns to plot, altr infers the numeric ones (and
  leaves the total row out of the chart).
- **Presentations**: title slides, section dividers, bulleted slides with
  indent levels (plain strings work too), chart slides with axis titles and
  number formats, full-width image slides, speaker notes. Common model slips are
  repaired: chart data on a mislabeled slide still becomes a chart slide.

Filenames from the model are sanitized to their base name, so output can never
escape the output directory. Image paths must point at existing local files -
the system prompt tells the model to only use files you mention.

## Themes and brand templates

Change the accent color and altr derives matching shades for headings, header
rows, and title slides, dark enough to keep the text on them readable:

```sh
altr make "..." --accent "#0F766E"
altr make "..." --accent "#0F766E" --palette "#0F766E,#F59E0B,#6366F1"
```

`--palette` sets the chart colors in series order. Without it, charts lead with
your accent, followed by the default colors. Only the default palette was picked
to be colorblind-safe, so check your own if that matters. In Python:

```python
from altr import OfficeAgent, Theme

agent = OfficeAgent(theme=Theme(accent="#0F766E"))
```

To match your brand fully, start every generated file from your own template so
fonts, colors, and slide masters come from it:

```sh
altr make "..." --docx-template brand.docx --pptx-template brand.pptx
altr render presentation deck.json --template brand.pptx
```

Custom `.pptx` templates must keep the stock layout order (0 title,
1 title+content, 2 section header, 5 title only). A template switches the
built-in theme off entirely: your fonts, colors, and masters are used untouched.

## PDF export

Pass `--pdf` to `make` or `render` to also export each created file as PDF.
Requires LibreOffice (`soffice`) on your PATH. From Python:

```python
from altr import to_pdf
to_pdf("output/report.docx")
```

## Which models work

Small local models can handle real document work. Twelve open-weight models, all
running on Ollama, each got eight tasks three times: six Word, Excel, and
PowerPoint files to create to spec, and two existing files to edit.

| Model | Passed | Creating files | Editing files |
| --- | --- | --- | --- |
| `ministral-3:8b` | **23/24** | 17/18 | 6/6 |
| `qwen3.5:9b` | **23/24** | 17/18 | 6/6 |
| `gemma4:e2b` | **22/24** | 16/18 | 6/6 |
| `gpt-oss:20b` | **22/24** | 16/18 | 6/6 |
| `gemma4:e4b` | **21/24** | 15/18 | 6/6 |
| `granite4:3b` | **20/24** | 15/18 | 5/6 |
| `qwen3.5:4b` | **20/24** | 14/18 | 6/6 |
| `ministral-3:3b` | **15/24** | 11/18 | 4/6 |
| `llama3.1:8b` | **13/24** | 11/18 | 2/6 |
| `qwen3.5:2b` | **11/24** | 10/18 | 1/6 |
| `llama3.2:3b` | **7/24** | 7/18 | 0/6 |
| `phi4-mini` | **4/24** | 4/18 | 0/6 |

A trial only passes if the file meets every check: is the total a formula over
the right cells, is the rest of the document untouched, did the chart survive?
The checks are code, so no model grades another.

Read the scores with two things in mind. With 24 trials each, a gap of one or two
passes means little. And altr was improved using failures from earlier runs of
these same tasks, so expect somewhat lower rates on work of your own.
[Results per task, raw data, and method](benchmarks/README.md).

### Benchmark your own model

```sh
altr bench --model openai/gpt-oss-120b --model openai/gpt-oss-20b
altr bench --base-url http://localhost:11434/v1 --api-key ollama --model qwen3.5:4b
```

You get `bench-results/report.md` with pass rates per task, why trials failed,
which checks were missed most, and the time, model calls, and tool errors per
trial. Each trial's file and full transcript are kept beside it. An interrupted
run picks up where it stopped.

`--task` and `--trials` change the size of the run, and `--reasoning-effort` sets
how long a reasoning model thinks.

No GPU or API key? Fork the repo and run the **Benchmark** workflow from the
Actions tab. It runs each model on GitHub's own runners.

## Contributing

PRs welcome - see [CONTRIBUTING.md](CONTRIBUTING.md). New block types, recipes,
and benchmark tasks are good places to start.

## License

[MIT](LICENSE) © Pasindu Suraweera
