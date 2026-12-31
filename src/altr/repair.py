"""Accept the near misses models make in tool arguments.

Small models in particular send the right content in slightly the wrong shape.
Fixing the unambiguous cases here beats another round trip that the model may
not recover from.
"""

from __future__ import annotations

import ast
import copy
import json
import re
from collections.abc import Iterator
from typing import Any, TypeVar

from pydantic import BaseModel, ValidationError

_Spec = TypeVar("_Spec", bound=BaseModel)

# No leading zeros (phone numbers, codes) and nothing a float would round.
_PLAIN_NUMBER = re.compile(r"^-?(?:0|[1-9]\d{0,14})(?:\.\d{1,10})?$")
_WANTS_CONTAINER = {"list_type", "dict_type", "model_type", "model_attributes_type"}
_MAX_PASSES = 4  # each pass can uncover problems nested in the last
_MAX_SHOWN = 5  # problems explained at once

# Common names for things altr calls something else.
_TAG_ALIASES = {
    "bullets": "bullet_list",
    "bulleted_list": "bullet_list",
    "unordered_list": "bullet_list",
    "list": "bullet_list",
    "ordered_list": "numbered_list",
    "blockquote": "quote",
    "text": "paragraph",
}


def number_from_text(value: Any) -> Any:
    """'320' -> 320; anything that is not plainly a number stays as it is."""
    if isinstance(value, str) and _PLAIN_NUMBER.match(value.strip()):
        text = value.strip()
        return float(text) if "." in text else int(text)
    return value


class InvalidArguments(ValueError):
    """Tool arguments no repair could save, explained for the model."""


def validate(spec_cls: type[_Spec], arguments: Any) -> tuple[_Spec, list[str]]:
    """Validate tool arguments, fixing lists and objects that arrived as strings
    of JSON and misspelled type names. Returns the spec and the fields it
    ignored. Raises InvalidArguments if the arguments are beyond repair."""
    repaired = copy.deepcopy(arguments)
    for attempt in range(_MAX_PASSES + 1):
        try:
            spec = spec_cls.model_validate(repaired)
            return spec, list(_ignored_fields(spec, repaired))
        except ValidationError as e:
            problems = e.errors(include_url=False)
        if attempt == _MAX_PASSES or not _fix(repaired, problems):
            break
    shown = [_explain(problem, repaired) for problem in problems[:_MAX_SHOWN]]
    if len(problems) > _MAX_SHOWN:
        shown.append(f"and {len(problems) - _MAX_SHOWN} more")
    raise InvalidArguments("\n".join(dict.fromkeys(shown)))


def _fix(arguments: Any, problems: list[dict]) -> bool:
    """Apply every fix the problems call for; False if there was none."""
    changed = False
    for problem in problems:
        value = problem["input"]
        if problem["type"] in _WANTS_CONTAINER and isinstance(value, str):
            decoded = _decode(value)
            if decoded is not None and _replace(arguments, problem["loc"], decoded):
                changed = True
        elif problem["type"] == "union_tag_invalid" and isinstance(value, dict):
            key = problem["ctx"]["discriminator"].strip("'")
            tag = _match_tag(problem["ctx"]["tag"], _expected_tags(problem))
            if tag:
                _, node = _walk(arguments, problem["loc"])
                node[key] = tag
                changed = True
    return changed


def _expected_tags(problem: dict) -> list[str]:
    return re.findall(r"'([^']+)'", problem["ctx"]["expected_tags"])


def _match_tag(tag: str, expected: list[str]) -> str | None:
    """'BulletList', 'bulletlist', or 'bullets' -> 'bullet_list'."""
    snake = re.sub(r"(?<=[a-z])(?=[A-Z])", "_", str(tag)).lower()
    snake = re.sub(r"[\s-]+", "_", snake.strip())
    squeezed = {name.replace("_", ""): name for name in expected}
    for guess in (_TAG_ALIASES.get(snake, snake), snake + "s", snake.removesuffix("s")):
        if match := squeezed.get(guess.replace("_", "")):
            return match
    return None


# --- explaining what is wrong -------------------------------------------------


def _explain(problem: dict, arguments: Any) -> str:
    """One problem in words a model can act on, without pydantic's jargon."""
    kind, value = problem["type"], problem["input"]
    path, _ = _walk(arguments, problem["loc"])
    where = _format_path(path)
    if kind == "missing":
        field = problem["loc"][-1]
        sent = ", ".join(map(str, value)) if isinstance(value, dict) else "nothing"
        return f"{where}: missing {field!r} (you sent: {sent or 'nothing'})"
    if kind == "union_tag_invalid":
        key = problem["ctx"]["discriminator"]
        return (
            f"{where}: {key} cannot be {problem['ctx']['tag']!r}, use one of: "
            + ", ".join(_expected_tags(problem))
        )
    if kind == "union_tag_not_found":
        key = problem["ctx"]["discriminator"]
        sent = ", ".join(map(str, value)) if isinstance(value, dict) else repr(value)
        return f"{where}: missing {key}, which says what this is (you sent: {sent})"
    if kind in _WANTS_CONTAINER and isinstance(value, str):
        wanted = "a list" if kind == "list_type" else "an object"
        return f"{where}: must be {wanted}, not a string{_json_problem(value)}"
    return f"{where}: {problem['msg'].removeprefix('Value error, ')}"


def _json_problem(text: str) -> str:
    if not text.lstrip().startswith(("[", "{")):
        return ""
    try:
        json.loads(text)
    except json.JSONDecodeError as e:
        around = text[max(e.pos - 25, 0) : e.pos + 10]
        return f". It is not valid JSON either: {e.msg} near {around!r}"
    return ""


def _format_path(path: list) -> str:
    text = "".join(f"[{s}]" if isinstance(s, int) else f".{s}" for s in path)
    return text.lstrip(".") or "arguments"


def _ignored_fields(spec: Any, sent: Any, path: str = "") -> Iterator[str]:
    """Fields the model sent that mean nothing here. Dropping them silently
    would leave it believing they worked."""
    if isinstance(spec, list) and isinstance(sent, list):
        for i, (item, raw) in enumerate(zip(spec, sent)):
            yield from _ignored_fields(item, raw, f"{path}[{i}]")
    elif isinstance(spec, BaseModel) and isinstance(sent, dict):
        fields = type(spec).model_fields
        for key, raw in sent.items():
            where = f"{path}.{key}".lstrip(".")
            if key in fields:
                yield from _ignored_fields(getattr(spec, key), raw, where)
            elif raw is not None:
                yield f"{where} (valid here: {', '.join(fields)})"


# --- finding and changing values ----------------------------------------------


def _decode(text: str) -> list | dict | None:
    for parse in (json.loads, ast.literal_eval):  # models also write Python
        try:
            value = parse(text.strip())
        except (ValueError, SyntaxError, MemoryError, RecursionError):
            continue
        if isinstance(value, (list, dict)):
            return value
    return None


def _walk(arguments: Any, location: tuple) -> tuple[list, Any]:
    """Follow a pydantic error location to the value it is about. Locations also
    name the union member that was tried; those steps are not in the data."""
    path, node = [], arguments
    for step in location:
        if isinstance(node, dict) and step in node:
            path.append(step)
            node = node[step]
        elif isinstance(node, list) and isinstance(step, int) and step < len(node):
            path.append(step)
            node = node[step]
    return path, node


def _replace(arguments: Any, location: tuple, value: Any) -> bool:
    path, node = _walk(arguments, location)
    if not path or not isinstance(node, str):
        return False
    _, parent = _walk(arguments, tuple(path[:-1]))
    parent[path[-1]] = value
    return True
