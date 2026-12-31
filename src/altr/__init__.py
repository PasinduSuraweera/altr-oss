"""altr - open source doc/excel/ppt skills for LLMs."""

from importlib.metadata import PackageNotFoundError, version

try:
    __version__ = version("altr-oss")
except PackageNotFoundError:  # running from a source tree that isn't installed
    __version__ = "0+unknown"

from .agent import DEFAULT_MODEL, GROQ_BASE_URL, OfficeAgent, RunResult
from .markdown import markdown_to_blocks
from .pdf import soffice_available, to_pdf
from .prompts import SYSTEM_PROMPT
from .recipes import RECIPES, Recipe, get_recipe
from .schemas import (
    DocumentSpec,
    EditDocumentSpec,
    EditPresentationSpec,
    EditSpreadsheetSpec,
    PresentationSpec,
    SpreadsheetSpec,
)
from .theme import Theme
from .tools import dispatch, get_tool_specs, get_tools

__all__ = [
    "OfficeAgent",
    "RunResult",
    "SYSTEM_PROMPT",
    "DEFAULT_MODEL",
    "GROQ_BASE_URL",
    "DocumentSpec",
    "SpreadsheetSpec",
    "PresentationSpec",
    "EditDocumentSpec",
    "EditSpreadsheetSpec",
    "EditPresentationSpec",
    "Theme",
    "Recipe",
    "RECIPES",
    "get_recipe",
    "get_tools",
    "get_tool_specs",
    "dispatch",
    "markdown_to_blocks",
    "to_pdf",
    "soffice_available",
]
