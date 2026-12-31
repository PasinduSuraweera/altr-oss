"""Reusable prompts for documents people ask for over and over.

A recipe is a prompt with {placeholders}. The built-in ones live in RECIPES;
any text file with {placeholders} works as a recipe too.
"""

from __future__ import annotations

import re
from collections.abc import Mapping
from dataclasses import dataclass, field
from pathlib import Path

_PLACEHOLDER = re.compile(r"\{([a-z][a-z0-9_]*)\}")


@dataclass(frozen=True)
class Recipe:
    name: str
    description: str
    prompt: str
    defaults: Mapping[str, str] = field(default_factory=dict)

    @property
    def variables(self) -> list[str]:
        """Placeholder names, in the order they first appear."""
        return list(dict.fromkeys(_PLACEHOLDER.findall(self.prompt)))

    def render(self, **values: str) -> str:
        """Fill in the placeholders. Raises ValueError for a missing or
        unknown name, so a typo never reaches the model."""
        if unknown := sorted(set(values) - set(self.variables)):
            raise ValueError(
                f"recipe {self.name!r} has no variable {', '.join(unknown)} "
                f"(it takes {', '.join(self.variables) or 'none'})"
            )
        filled = {**self.defaults, **values}
        if missing := [name for name in self.variables if name not in filled]:
            raise ValueError(f"recipe {self.name!r} needs {', '.join(missing)}")
        return _PLACEHOLDER.sub(lambda m: str(filled[m.group(1)]), self.prompt)


def get_recipe(name_or_path: str | Path) -> Recipe:
    """A built-in recipe by name, or one read from a text file."""
    name = str(name_or_path)
    if name in RECIPES:
        return RECIPES[name]
    path = Path(name)
    if path.is_file():
        return Recipe(path.stem, f"from {path}", path.read_text(encoding="utf-8").strip())
    raise ValueError(f"no recipe {name!r} (built in: {', '.join(RECIPES)})")


_BUILT_IN = [
    Recipe(
        "report",
        "Word report with a summary, findings table, and next steps",
        "Write a Word report about {topic} for {audience}. Open with a short "
        "executive summary, then cover background, findings, and recommendations "
        "under their own headings. Put the key figures in a table. Close with a "
        "numbered list of next steps. Show page numbers in the footer.",
        {"audience": "a general business audience"},
    ),
    Recipe(
        "proposal",
        "Word project proposal with scope, timeline, and costs",
        "Write a Word project proposal for {topic}, addressed to {client}. Cover "
        "the problem, the proposed solution, scope (with a nested list of what is "
        "in and out), a timeline table, a cost table with a total, and the terms. "
        "Put the project name in the header and page numbers in the footer.",
        {"client": "the client"},
    ),
    Recipe(
        "meeting-minutes",
        "Word minutes with decisions and an action table",
        "Write Word meeting minutes from these notes: {topic}. Record the date, "
        "attendees, and agenda, summarize each discussion point, list the "
        "decisions, and finish with a table of action items with owner and due "
        "date. Use only facts from the notes and write 'not recorded' for anything "
        "they leave out.",
    ),
    Recipe(
        "sop",
        "Word standard operating procedure with numbered steps",
        "Write a Word standard operating procedure for {topic}. Cover purpose, "
        "scope, roles, what is needed beforehand, the procedure as numbered steps "
        "with nested sub-steps, how to handle problems, and a revision history "
        "table. Watermark it {status} and show page numbers in the footer.",
        {"status": "DRAFT"},
    ),
    Recipe(
        "budget",
        "Excel budget with formula totals and a chart",
        "Make an Excel budget for {topic} covering {period}. Use one row per cost "
        "item and one column per period, with currency number formats, a formula "
        "for each row's total, and a Total row of formulas at the bottom. Include "
        "a bar chart of total cost by item with axis titles.",
        {"period": "the next 12 months"},
    ),
    Recipe(
        "project-tracker",
        "Excel task tracker with a status summary",
        "Make an Excel project tracker for {topic}. The first sheet lists tasks "
        "with owner, start date, due date, status, and percent complete, using date "
        "and percent number formats. A second sheet counts tasks by status with "
        "COUNTIF formulas and charts the result.",
    ),
    Recipe(
        "invoice",
        "Excel invoice with line totals, tax, and amount due",
        "Make an Excel invoice for {topic}. Use one row per line item with "
        "quantity, unit price, and a formula for the line total, then rows for the "
        "subtotal, tax at {tax_rate}, and the amount due, all as formulas. Use "
        "currency number formats.",
        {"tax_rate": "0%"},
    ),
    Recipe(
        "pitch-deck",
        "PowerPoint pitch deck with a chart and speaker notes",
        "Create a {slides}-slide PowerPoint pitch deck for {topic}. Cover the "
        "problem, solution, market, business model, traction, competition, team, "
        "and the ask. Use a chart slide with axis titles for the market or "
        "traction numbers, keep bullets short, and give every slide speaker notes.",
        {"slides": "10"},
    ),
    Recipe(
        "status-update",
        "PowerPoint status deck: progress, metrics, risks",
        "Create a short PowerPoint status deck about {topic} for {audience}. Cover "
        "progress since last time, a chart slide of the main metric, risks with "
        "their mitigations, and the plan for the next period. Give every slide "
        "speaker notes.",
        {"audience": "stakeholders"},
    ),
    Recipe(
        "lesson",
        "PowerPoint lesson with examples and a recap",
        "Create a PowerPoint lesson that teaches {topic} to {audience}. Start with "
        "the learning goals, split the material into sections with divider slides, "
        "give a worked example for each idea, and end with practice questions and a "
        "recap. Put the explanation the teacher should give in the speaker notes.",
        {"audience": "beginners"},
    ),
]

RECIPES: dict[str, Recipe] = {recipe.name: recipe for recipe in _BUILT_IN}
