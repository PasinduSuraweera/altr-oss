import asyncio
import json

import pytest

import altr
from altr.agent import _EDIT_HINTS, _tools_for
from altr.cli import main
from altr.recipes import RECIPES, Recipe, get_recipe


@pytest.mark.parametrize("recipe", RECIPES.values(), ids=lambda r: r.name)
def test_built_in_recipes(recipe):
    prompt = recipe.render(topic="solar drones")
    assert "solar drones" in prompt and "{" not in prompt
    assert set(recipe.defaults) == set(recipe.variables) - {"topic"}
    # Wording that looks like an edit would send extra tool schemas.
    assert not _EDIT_HINTS.search(prompt)


def test_recipe_variables():
    recipe = Recipe("r", "", "{topic} in {place}, {topic}", {"place": "Kandy"})
    assert recipe.variables == ["topic", "place"]
    assert recipe.render(topic="{place}") == "{place} in Kandy, {place}"
    with pytest.raises(ValueError, match="needs topic"):
        recipe.render()
    with pytest.raises(ValueError, match="no variable palce"):
        recipe.render(topic="x", palce="y")


def test_recipe_from_file(tmp_path):
    path = tmp_path / "memo.txt"
    path.write_text("Write a memo about {topic}.\n")
    assert get_recipe(path).render(topic="rain") == "Write a memo about rain."
    with pytest.raises(ValueError, match="built in: report"):
        get_recipe("nope")


def _names(prompt, mode="auto"):
    return {t["function"]["name"] for t in _tools_for(prompt, mode)}


def test_auto_mode_sends_only_the_edit_tools_a_prompt_needs():
    assert "edit_spreadsheet" in _names("update budget.xlsx")
    assert "edit_document" not in _names("update budget.xlsx")
    assert "edit_presentation" in _names("change the title of my slides")
    assert {"edit_document", "edit_spreadsheet"} <= _names("fix a.docx using b.xlsx")
    assert len(_names("write a guide to change management")) == 3
    assert len(_names("anything", "all")) == 7


def test_cli_lists_and_shows_recipes(capsys):
    assert main(["recipes"]) == 0
    assert "pitch-deck" in capsys.readouterr().out
    assert main(["recipes", "pitch-deck"]) == 0
    assert "slides: defaults to '10'" in capsys.readouterr().out
    assert main(["recipes", "nope"]) == 2


def test_cli_make_fills_in_a_recipe(monkeypatch, tmp_path):
    seen = {}

    class FakeAgent:
        def __init__(self, **options):
            seen.update(options)

        def run(self, prompt):
            seen["prompt"] = prompt
            return altr.RunResult(files=[tmp_path / "x.pptx"])

    monkeypatch.setattr("altr.cli.OfficeAgent", FakeAgent)
    code = main(["make", "--recipe", "pitch-deck", "--var", "slides=6", "drones",
                 "--accent", "#0F766E", "--palette", "#111111,#222222"])
    assert code == 0
    assert seen["prompt"].startswith("Create a 6-slide PowerPoint pitch deck for drones.")
    assert seen["theme"].accent == "0F766E"
    assert seen["theme"].series == ("111111", "222222")


@pytest.mark.parametrize("argv", [
    ["make"],
    ["make", "--recipe", "report"],
    ["make", "x", "--var", "a=b"],
    ["make", "x", "--recipe", "report", "--var", "audience"],
    ["make", "x", "--accent", "teal", "--api-key", "k"],
])
def test_cli_make_rejects_bad_input(argv, capsys):
    assert main(argv) == 2
    assert capsys.readouterr().err.startswith("altr: ")


def test_cli_render_with_accent(tmp_path):
    spec = tmp_path / "s.json"
    spec.write_text(json.dumps({"filename": "a.docx", "blocks": [{"type": "paragraph", "text": "x"}]}))
    assert main(["render", "document", str(spec), "--out", str(tmp_path), "--accent", "#0F766E"]) == 0
    assert (tmp_path / "a.docx").exists()


def test_mcp_server_offers_recipes_and_its_own_version():
    types = pytest.importorskip("mcp.types")
    from altr.mcp_server import build_server

    server = build_server("output")
    assert server.create_initialization_options().server_version == altr.__version__

    async def ask(request):
        return (await server.request_handlers[type(request)](request)).root

    listed = asyncio.run(ask(types.ListPromptsRequest(method="prompts/list")))
    assert {p.name for p in listed.prompts} == set(RECIPES)
    prompt = asyncio.run(ask(types.GetPromptRequest(
        method="prompts/get",
        params=types.GetPromptRequestParams(name="report", arguments={"topic": "tea"}))))
    assert "tea" in prompt.messages[0].content.text
