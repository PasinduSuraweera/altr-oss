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
from typing import Any, TypeVar

from pydantic import BaseModel, ValidationError

_Spec = TypeVar("_Spec", bound=BaseModel)

# No leading zeros (phone numbers, codes) and nothing a float would round.
_PLAIN_NUMBER = re.compile(r"^-?(?:0|[1-9]\d{0,14})(?:\.\d{1,10})?$")
_WANTS_CONTAINER = {"list_type", "dict_type", "model_type", "model_attributes_type"}
_MAX_PASSES = 4  # each pass can uncover encoded values nested in the last


def number_from_text(value: Any) -> Any:
    """'320' -> 320; anything that is not plainly a number stays as it is."""
    if isinstance(value, str) and _PLAIN_NUMBER.match(value.strip()):
        text = value.strip()
        return float(text) if "." in text else int(text)
    return value


def validate(spec_cls: type[_Spec], arguments: Any) -> _Spec:
    """Validate tool arguments, unwrapping lists and objects that arrived as
    strings of JSON. Raises the original ValidationError if that doesn't help."""
    try:
        return spec_cls.model_validate(arguments)
    except ValidationError as e:
        original = error = e
    repaired = copy.deepcopy(arguments)
    for _ in range(_MAX_PASSES):
        if not _unwrap_strings(repaired, error):
            break
        try:
            return spec_cls.model_validate(repaired)
        except ValidationError as e:
            error = e
    # Once something was unwrapped, its real errors are the useful ones.
    raise error if repaired != arguments else original


def _unwrap_strings(arguments: Any, error: ValidationError) -> bool:
    """Decode the strings an error says should be lists or objects."""
    changed = False
    for problem in error.errors(include_url=False):
        if problem["type"] not in _WANTS_CONTAINER or not isinstance(problem["input"], str):
            continue
        decoded = _decode(problem["input"])
        if decoded is not None and _replace(arguments, problem["loc"], decoded):
            changed = True
    return changed


def _decode(text: str) -> list | dict | None:
    for parse in (json.loads, ast.literal_eval):  # models also write Python
        try:
            value = parse(text.strip())
        except (ValueError, SyntaxError, MemoryError, RecursionError):
            continue
        if isinstance(value, (list, dict)):
            return value
    return None


def _replace(arguments: Any, location: tuple, value: Any) -> bool:
    """Set the value at a pydantic error location, which also names the union
    member it tried; those steps are not part of the data."""
    parent, key, node = None, None, arguments
    for step in location:
        if isinstance(node, dict) and step in node:
            parent, key, node = node, step, node[step]
        elif isinstance(node, list) and isinstance(step, int) and step < len(node):
            parent, key, node = node, step, node[step]
    if parent is None or not isinstance(node, str):
        return False
    parent[key] = value
    return True
