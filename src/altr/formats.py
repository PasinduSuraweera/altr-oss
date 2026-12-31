"""Clean up Excel number formats written by models.

Excel refuses to open a workbook cleanly when a format code holds unquoted
letters it doesn't know ('USD #,##0'), so stray text is quoted here instead of
being passed through.
"""

from __future__ import annotations

import re

_ALIASES = {
    "currency": "$#,##0.00",
    "percent": "0.0%",
    "percentage": "0.0%",
    "integer": "#,##0",
    "number": "#,##0.00",
    "date": "yyyy-mm-dd",
    "general": "General",
}

# Spans whose letters are already legal: "text", [Red], \x, _x, *x.
_PROTECTED = r'"[^"]*"|\[[^\]]*\]|[\\_*].'
_SPLIT = re.compile(rf"({_PROTECTED}|General|AM/PM|A/P|E[+-]|[^\W\d_]+)", re.IGNORECASE)
_DATE_WORD = re.compile(r"^(y{1,4}|m{1,5}|d{1,4}|h{1,2}|s{1,2})+$", re.IGNORECASE)


def normalize_number_format(code: str) -> str:
    """Return a format code Excel accepts; raises ValueError if hopeless."""
    code = code.strip()
    if not code:
        raise ValueError("number format is empty (use e.g. '#,##0.00')")
    if code.lower() in _ALIASES:
        return _ALIASES[code.lower()]
    if code.count('"') % 2:
        raise ValueError(f"unbalanced quotes in number format {code!r}")
    if code.count(";") > 3:
        raise ValueError(f"too many ';' sections in number format {code!r}")

    # In '0.0M' the letter is a suffix, but in 'mm:ss.0' it is a time.
    bare = re.sub(_PROTECTED, "", code)
    is_number = bool(re.search(r"[#0?]", bare)) and not re.search(r":|s\.0", bare, re.I)

    parts = []
    for part in _SPLIT.split(code):
        if part.isalpha() and part.lower() != "general":
            if is_number or not _DATE_WORD.match(part):
                part = f'"{part}"'
        parts.append(part)
    return "".join(parts)
