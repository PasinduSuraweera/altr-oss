"""A small markdown-to-blocks converter.

Supports the subset that maps cleanly onto document blocks: #-headings,
nested bullet (-/*/+) and numbered (1.) lists, > blockquotes, pipe tables, and
paragraphs. Inline formatting (**bold**, *italic*, `code`) is left in the
text; the docx renderer turns it into styled runs.
"""

from __future__ import annotations

import re

from .schemas import BulletList, Heading, ListItem, NumberedList, Paragraph, Quote, Table

_HEADING = re.compile(r"^(#{1,9})\s+(.*)$")
_LIST_ITEM = re.compile(r"^(?P<indent>\s*)(?:[-*+]|(?P<number>\d{1,9})[.)])\s+(?P<text>.*)$")
_QUOTE = re.compile(r"^(?:>\s?)+")
_TABLE_DIVIDER = re.compile(r"^\|?[\s:|-]+\|?$")

MarkdownBlock = Heading | Paragraph | BulletList | NumberedList | Quote | Table


class _ListBuilder:
    """Collects consecutive list lines, tracking nesting by indentation."""

    def __init__(self, numbered: bool, start: int) -> None:
        self.numbered = numbered
        self.start = start
        self.items: list[ListItem] = []
        self._indents: list[int] = []  # marker column of each open level

    def add(self, indent: int, numbered: bool, text: str) -> None:
        # One stray space is sloppy typing, not a new level.
        while self._indents and indent < self._indents[-1] - 1:
            self._indents.pop()
        if not self._indents or indent >= self._indents[-1] + 2:
            self._indents.append(indent)
        level = len(self._indents) - 1
        self.items.append(
            ListItem(
                text=text,
                level=min(level, 8),
                numbered=None if numbered == self.numbered else numbered,
            )
        )

    def is_continued_by(self, indent: int, numbered: bool) -> bool:
        """Whether an item belongs here; a top-level item of the other kind
        starts a new list instead."""
        top_level = indent < self._indents[0] + 2
        return not top_level or numbered == self.numbered

    def build(self) -> BulletList | NumberedList:
        items = [
            item.text if item.level == 0 and item.numbered is None else item
            for item in self.items
        ]
        if self.numbered:
            return NumberedList(items=items, start=self.start)
        return BulletList(items=items)


def markdown_to_blocks(text: str) -> list[MarkdownBlock]:
    """Convert markdown text into document blocks."""
    blocks: list[MarkdownBlock] = []
    paragraph: list[str] = []
    quote: list[str] = []
    table: list[list[str]] = []
    items: _ListBuilder | None = None
    after_blank = False

    def flush() -> None:
        nonlocal paragraph, quote, table, items
        if paragraph:
            blocks.append(Paragraph(text=" ".join(paragraph)))
            paragraph = []
        if quote:
            if quote_text := _join_quote(quote):
                blocks.append(Quote(text=quote_text))
            quote = []
        if items:
            blocks.append(items.build())
            items = None
        if table:
            blocks.append(Table(headers=table[0], rows=table[1:]))
            table = []

    for raw in text.splitlines():
        raw = raw.expandtabs(4)
        line = raw.strip()
        if not line:
            after_blank = True
            if not items:  # a list may resume after a blank line
                flush()
            continue
        was_after_blank, after_blank = after_blank, False
        indent = len(raw) - len(raw.lstrip())

        if m := _LIST_ITEM.match(raw):
            numbered = m["number"] is not None
            if items and not items.is_continued_by(indent, numbered):
                flush()
            if not items:
                flush()
                items = _ListBuilder(numbered, start=int(m["number"] or 1))
            items.add(indent, numbered, m["text"].strip())
            continue

        if items:
            if indent >= 2:  # wrapped text of the item above
                items.items[-1].text += " " + line
                continue
            flush()

        if m := _HEADING.match(line):
            flush()
            blocks.append(Heading(level=len(m.group(1)), text=m.group(2).strip()))
            continue

        if m := _QUOTE.match(line):
            if not quote:
                flush()
            quote.append(line[m.end() :].strip())
            continue

        if line.startswith("|") and "|" in line[1:]:
            if _TABLE_DIVIDER.match(line):
                continue  # the |---|---| row under the header
            if not table:
                flush()
            table.append([c.strip() for c in line.strip("|").split("|")])
            continue

        if quote or table or was_after_blank:
            flush()
        paragraph.append(line)

    flush()
    return blocks


def _join_quote(lines: list[str]) -> str:
    """Re-wrap quoted lines: blank lines and list items start a new paragraph."""
    paragraphs = [""]
    for line in lines:
        if not line or _LIST_ITEM.match(line):
            paragraphs.append(line)
        else:
            paragraphs[-1] = f"{paragraphs[-1]} {line}".strip()
    return "\n".join(p for p in paragraphs if p)


_INLINE = re.compile(r"(\*\*.+?\*\*|\*.+?\*|`.+?`)")


def split_inline(text: str) -> list[tuple[str, str]]:
    """Split text into (style, text) runs; style is '', 'bold', 'italic', or 'code'."""
    runs: list[tuple[str, str]] = []
    for part in _INLINE.split(text):
        if not part:
            continue
        if part.startswith("**") and part.endswith("**") and len(part) > 4:
            runs.append(("bold", part[2:-2]))
        elif part.startswith("`") and part.endswith("`") and len(part) > 2:
            runs.append(("code", part[1:-1]))
        elif part.startswith("*") and part.endswith("*") and len(part) > 2:
            runs.append(("italic", part[1:-1]))
        else:
            runs.append(("", part))
    return runs
