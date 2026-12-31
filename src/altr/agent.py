"""A minimal tool-calling loop for any OpenAI-compatible endpoint.

Defaults target Groq and openai/gpt-oss-120b, but base_url/model can point at
Ollama, vLLM, LM Studio, or anything else that speaks chat completions.
"""

from __future__ import annotations

import json
import os
import re
import time
from dataclasses import dataclass, field
from pathlib import Path
from types import SimpleNamespace

from openai import BadRequestError, InternalServerError, OpenAI, RateLimitError

from .prompts import SYSTEM_PROMPT
from .theme import DEFAULT_THEME, Theme
from .tools import dispatch, get_tools

GROQ_BASE_URL = "https://api.groq.com/openai/v1"
DEFAULT_MODEL = "openai/gpt-oss-120b"


_MAX_NUDGES = 2
_NUDGE = (
    "Nothing was run: your reply was not a tool call. If the task is not done "
    "yet, call the tool now through the tool-calling interface, not as text."
)


def _call_in_text(text: str, tool_names: list[str]):
    """A tool call written out in the reply, the way small models do when they
    miss the tool-calling format: {"name": ..., "arguments": {...}} or
    tool_name({...}). None if there isn't a clear one."""
    start = text.find("{")
    if start < 0:
        return None
    try:
        found, _ = json.JSONDecoder().raw_decode(text[start:])
    except json.JSONDecodeError:
        return None
    if found.get("name") in tool_names:
        name, arguments = found["name"], found.get("arguments", found.get("parameters"))
    else:
        before = re.search(r"(\w+)\s*\(?\s*$", text[:start])
        name, arguments = before and before[1], found
    if name not in tool_names or not isinstance(arguments, dict):
        return None
    function = SimpleNamespace(name=name, arguments=json.dumps(arguments))
    return SimpleNamespace(id=f"text-{len(text)}-{start}", function=function)


def _looks_like_a_call(text: str, tool_names: list[str]) -> bool:
    names = "|".join(tool_names)
    return bool(re.search(rf"\b({names})\b[\"']?\s*[({{\[,]", text))


# What Ollama and llama.cpp say when a model's tool call is not valid JSON.
_MALFORMED_CALL = re.compile(
    r"invalid character|unexpected end of JSON|parsing tool call|failed to parse",
    re.IGNORECASE,
)


def _malformed_call_feedback(error: InternalServerError) -> str | None:
    """Feedback for the model when a local server could not parse its tool call.

    Ollama answers 500 instead of returning the broken call. Returns None for
    real server failures, which should keep raising.
    """
    if not _MALFORMED_CALL.search(str(error)):
        return None
    return (
        "Your last tool call was not valid JSON, so it could not be run "
        f"({error}). Call the tool again with complete, valid JSON arguments."
    )


def _tool_use_failure_feedback(error: BadRequestError) -> str | None:
    """Feedback for the model when the endpoint rejected its own tool call.

    Some endpoints (Groq) validate tool-call arguments against the JSON schema
    server-side and answer 400 with code 'tool_use_failed' instead of returning
    the call. Returns None for unrelated 400s, which should keep raising.
    """
    body = error.body if isinstance(error.body, dict) else {}
    body = body.get("error", body)
    if not isinstance(body, dict) or body.get("code") != "tool_use_failed":
        return None
    parts = [
        "Your last tool call was rejected because its arguments did not match "
        "the tool's parameter schema.",
        str(body.get("message", "")),
    ]
    failed = body.get("failed_generation")
    if failed:
        parts.append(f"This is the call you attempted:\n{failed}")
    parts.append(
        "Call the tool again with arguments that follow the schema exactly - "
        "same field names, same 'type'/'layout' values, all required fields."
    )
    return "\n\n".join(p for p in parts if p)


_CREATE_TOOLS = ["create_document", "create_spreadsheet", "create_presentation"]

# What marks a prompt as being about each kind of file: its extension, or
# failing any extension, what people call it.
_EDIT_TOOLS = {
    "edit_document": (r"\.docx\b", r"\b(word|docs?|documents?)\b"),
    "edit_spreadsheet": (
        r"\.xlsx\b", r"\b(excel|spreadsheets?|workbooks?|worksheets?|sheets?)\b"
    ),
    "edit_presentation": (
        r"\.pptx\b", r"\b(powerpoint|presentations?|decks?|slides?)\b"
    ),
}

_EDIT_HINTS = re.compile(
    r"\.(docx|xlsx|pptx)\b|\b(edit|update|modify|revise|change|fix|rename|append|"
    r"insert|delete|remove|existing|add .{0,40}(to|into))\b",
    re.IGNORECASE,
)


def _tools_for(prompt: str, mode: str) -> list[dict]:
    """Pick which tool schemas to send.

    'all' always sends every tool - right for paid tiers with real token
    budgets. 'create' sends only the create tools. 'auto' (the default)
    sends edit tools only when the prompt suggests an existing file, and only
    for the kinds of file it mentions: tool schemas are prompt tokens on every
    round, and all seven together would blow tight per-minute budgets like
    Groq's free tier.
    """
    if mode == "all":
        return get_tools()
    if mode == "create":
        return get_tools(_CREATE_TOOLS)
    if mode != "auto":
        raise ValueError(f"tools must be 'auto', 'all', or 'create', not {mode!r}")
    if not _EDIT_HINTS.search(prompt):
        return get_tools(_CREATE_TOOLS)
    for signs in zip(*_EDIT_TOOLS.values()):  # extensions first, then words
        matched = [
            tool
            for tool, sign in zip(_EDIT_TOOLS, signs)
            if re.search(sign, prompt, re.IGNORECASE)
        ]
        if matched:
            return get_tools([*_CREATE_TOOLS, "read_office_file", *matched])
    return get_tools(_CREATE_TOOLS)  # no file is named, so nothing to edit


def _rate_limit_delay(error: RateLimitError) -> float:
    """Seconds to wait before retrying a 429, from the provider's own hint.

    Groq puts 'Please try again in 7.66s' in the message; fall back to the
    Retry-After header, then to a safe default.
    """
    body = error.body if isinstance(error.body, dict) else {}
    body = body.get("error", body) if isinstance(body, dict) else {}
    match = re.search(r"try again in ([0-9.]+)s", str(body.get("message", "")))
    if match:
        return min(float(match.group(1)) + 1.0, 90.0)
    retry_after = error.response.headers.get("retry-after")
    if retry_after and retry_after.replace(".", "", 1).isdigit():
        return min(float(retry_after) + 1.0, 90.0)
    return 15.0


@dataclass
class RunResult:
    """Files created during a run, plus the model's final text reply.

    `rounds` counts model calls, `errors` holds every tool-call error the model
    was shown and had to correct, and `messages` is the whole conversation.
    """

    files: list[Path] = field(default_factory=list)
    reply: str = ""
    rounds: int = 0
    errors: list[str] = field(default_factory=list)
    messages: list[dict] = field(default_factory=list, repr=False)


class OfficeAgent:
    def __init__(
        self,
        model: str = DEFAULT_MODEL,
        base_url: str = GROQ_BASE_URL,
        api_key: str | None = None,
        out_dir: str | Path = "output",
        max_rounds: int = 8,
        temperature: float = 0.3,
        max_completion_tokens: int | None = None,
        tools: str = "auto",
        reasoning_effort: str | None = None,
        timeout: float | None = None,
        docx_template: str | Path | None = None,
        pptx_template: str | Path | None = None,
        theme: Theme = DEFAULT_THEME,
        client: OpenAI | None = None,
    ) -> None:
        api_key = api_key or os.environ.get("GROQ_API_KEY") or os.environ.get("OPENAI_API_KEY")
        if client is None and not api_key:
            raise ValueError(
                "no API key: pass api_key= or set GROQ_API_KEY (or OPENAI_API_KEY)"
            )
        # The SDK gives up after 10 minutes and starts over, which a local model
        # on a CPU can need for one long document.
        options = {} if timeout is None else {"timeout": timeout, "max_retries": 0}
        self.client = client or OpenAI(base_url=base_url, api_key=api_key, **options)
        self.model = model
        self.out_dir = Path(out_dir)
        self.max_rounds = max_rounds
        # Low temperature: tool arguments are structured output, and sampling
        # hot is where most schema misses and threadbare content come from.
        self.temperature = temperature
        # Optional output cap. Some providers count it against per-minute
        # token limits up front, so capping it lets big requests through
        # tiers they would otherwise never fit (e.g. Groq free tier).
        self.max_completion_tokens = max_completion_tokens
        self.tools = tools  # 'auto' | 'all' | 'create' - see _tools_for
        self.theme = theme
        # How long a reasoning model thinks before answering, for endpoints that
        # support it: 'low', 'medium', 'high', or 'none' on Ollama.
        self.reasoning_effort = reasoning_effort
        self.templates: dict[str, Path] = {}
        if docx_template:
            self.templates["docx"] = Path(docx_template)
        if pptx_template:
            self.templates["pptx"] = Path(pptx_template)

    def run(self, prompt: str) -> RunResult:
        """Ask the model to fulfil `prompt`, executing its tool calls."""
        messages: list[dict] = [
            {"role": "system", "content": SYSTEM_PROMPT},
            {"role": "user", "content": prompt},
        ]
        result = RunResult(messages=messages)

        request: dict = {
            "model": self.model,
            "tools": _tools_for(prompt, self.tools),
            "tool_choice": "auto",
            "temperature": self.temperature,
        }
        if self.max_completion_tokens is not None:
            request["max_completion_tokens"] = self.max_completion_tokens
        if self.reasoning_effort is not None:
            request["reasoning_effort"] = self.reasoning_effort

        tool_names = [tool["function"]["name"] for tool in request["tools"]]
        nudges = 0
        rate_limit_waits = 0
        while result.rounds < self.max_rounds:
            try:
                response = self.client.chat.completions.create(
                    messages=messages, **request
                )
            except (BadRequestError, InternalServerError) as e:
                if isinstance(e, InternalServerError):
                    feedback = _malformed_call_feedback(e)
                else:
                    feedback = _tool_use_failure_feedback(e)
                if feedback is None:
                    raise
                messages.append({"role": "user", "content": feedback})
                result.errors.append(feedback)
                result.rounds += 1
                continue
            except RateLimitError as e:
                rate_limit_waits += 1
                if rate_limit_waits > 3:
                    raise
                time.sleep(_rate_limit_delay(e))
                continue  # waiting doesn't consume a round
            result.rounds += 1
            message = response.choices[0].message
            tool_calls = message.tool_calls

            if not tool_calls:
                text = message.content or ""
                if call := _call_in_text(text, tool_names):
                    tool_calls = [call]
                else:
                    messages.append({"role": "assistant", "content": text})
                    stalled = _looks_like_a_call(text, tool_names) or not (
                        text.strip() or result.files
                    )
                    if stalled and nudges < _MAX_NUDGES:
                        nudges += 1
                        messages.append({"role": "user", "content": _NUDGE})
                        result.errors.append(_NUDGE)
                        continue
                    result.reply = text
                    return result

            messages.append(
                {
                    "role": "assistant",
                    "content": message.content or "",
                    "tool_calls": [
                        {
                            "id": tc.id,
                            "type": "function",
                            "function": {
                                "name": tc.function.name,
                                "arguments": tc.function.arguments,
                            },
                        }
                        for tc in tool_calls
                    ],
                }
            )
            for tc in tool_calls:
                outcome = dispatch(
                    tc.function.name,
                    tc.function.arguments,
                    self.out_dir,
                    self.templates,
                    self.theme,
                )
                if not outcome.get("ok"):
                    result.errors.append(outcome.get("error", ""))
                if outcome.get("ok") and "file" in outcome:  # reads return no file
                    path = Path(outcome["file"])
                    if path not in result.files:
                        result.files.append(path)
                messages.append(
                    {
                        "role": "tool",
                        "tool_call_id": tc.id,
                        "content": json.dumps(outcome),
                    }
                )

        result.reply = "stopped: reached max tool-call rounds"
        return result
