"""Inserting, deleting, and restyling slides."""

import warnings

import pytest
from pptx import Presentation

from altr.tools import dispatch


@pytest.fixture
def deck(tmp_path):
    slides = [{"layout": "title", "title": "A", "subtitle": "s"},
              {"title": "B", "bullets": ["one", {"text": "sub", "level": 1}]},
              {"title": "C", "bullets": ["x"]}]
    outcome = dispatch("create_presentation", {"filename": "d.pptx", "slides": slides}, tmp_path)
    assert outcome["ok"], outcome
    return tmp_path / "d.pptx"


def _edit(path, *edits):
    with warnings.catch_warnings():
        warnings.simplefilter("error")  # zipfile warns when a part name repeats
        outcome = dispatch(
            "edit_presentation", {"path": str(path), "edits": list(edits)}, path.parent
        )
    assert outcome["ok"], outcome
    return Presentation(str(path))


def _titles(prs):
    return [s.shapes.title.text for s in prs.slides]


def test_insert_delete_and_append_use_original_indexes(deck):
    prs = _edit(deck,
                {"op": "delete_slide", "index": 0},
                {"op": "insert_slides", "before": 2, "slides": [
                    {"title": "N1", "bullets": ["x"]}, {"title": "N2", "bullets": ["x"]}]},
                {"op": "append_slides", "slides": [{"title": "Z", "bullets": ["x"]}]},
                {"op": "set_slide_title", "index": 1, "title": "B!"})
    assert _titles(prs) == ["B!", "N1", "N2", "C", "Z"]


def test_set_bullets_keeps_each_levels_look(deck):
    prs = _edit(deck, {"op": "set_bullets", "index": 1, "bullets": [
        "n1", {"text": "n2", "level": 1}, "n3"]})
    paras = prs.slides[1].placeholders[1].text_frame.paragraphs
    assert [(p.text, p.level) for p in paras] == [("n1", 0), ("n2", 1), ("n3", 0)]
    assert [p.runs[0].font.size.pt for p in paras] == [18, 16, 18]


def test_retitling_keeps_the_title_style(deck):
    prs = _edit(deck, {"op": "set_slide_title", "index": 1, "title": "New"})
    run = prs.slides[1].shapes.title.text_frame.paragraphs[0].runs[0]
    assert run.font.size.pt == 28 and run.font.bold


def test_style_text(deck):
    prs = _edit(deck, {"op": "style_text", "index": 1, "target": "title", "color": "#c00000"},
                {"op": "style_text", "index": 1, "size": 30, "italic": True})
    slide = prs.slides[1]
    assert str(slide.shapes.title.text_frame.paragraphs[0].runs[0].font.color.rgb) == "C00000"
    for para in slide.placeholders[1].text_frame.paragraphs:
        assert para.runs[0].font.size.pt == 30 and para.runs[0].font.italic


def test_errors(deck):
    for edits, message in (
        ([{"op": "delete_slide", "index": 9}], "out of range"),
        ([{"op": "delete_slide", "index": 1},
          {"op": "set_slide_title", "index": 1, "title": "x"}], "deleted"),
        ([{"op": "delete_slide", "index": i} for i in range(3)], "every slide"),
    ):
        outcome = dispatch("edit_presentation", {"path": str(deck), "edits": edits}, deck.parent)
        assert outcome["ok"] is False and message in outcome["error"]


def test_replace_text_reaches_tables(tmp_path):
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.shapes.add_table(1, 1, 0, 0, 999999, 999999).table.cell(0, 0).text = "Old name"
    prs.save(str(tmp_path / "t.pptx"))
    prs = _edit(tmp_path / "t.pptx", {"op": "replace_text", "find": "Old", "replace": "New"})
    assert prs.slides[0].shapes[0].table.cell(0, 0).text == "New name"


def test_decks_from_a_brand_template_are_not_restyled(tmp_path, deck):
    outcome = dispatch("edit_presentation", {"path": str(deck), "edits": [
        {"op": "append_slides", "slides": [{"title": "Z", "bullets": ["x"]}]}]},
        tmp_path, templates={"pptx": deck})
    assert outcome["ok"]
    run = Presentation(str(deck)).slides[-1].shapes.title.text_frame.paragraphs[0].runs[0]
    assert run.font.size is None
