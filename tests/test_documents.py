"""Nested lists, quotes, headers, footers, and watermarks."""

from docx import Document
from docx.oxml.ns import qn

from altr.markdown import markdown_to_blocks
from altr.schemas import BulletList, NumberedList, Paragraph, Quote
from altr.tools import dispatch


def _create(tmp_path, **spec):
    outcome = dispatch("create_document", {"filename": "a.docx", **spec}, tmp_path)
    assert outcome["ok"], outcome
    return Document(str(tmp_path / "a.docx"))


def _edit(tmp_path, *edits):
    path = str(tmp_path / "a.docx")
    outcome = dispatch("edit_document", {"path": path, "edits": list(edits)}, tmp_path)
    assert outcome["ok"], outcome
    return Document(path)


def _items(block):
    return [
        item if isinstance(item, str) else (item.text, item.level, item.numbered)
        for item in block.items
    ]


def test_markdown_nested_and_mixed_lists():
    (block,) = markdown_to_blocks(
        "1. a\n   - b\n     - c\n   - d\n2. e\n   1. f\n\n3. g\n"
    )
    assert isinstance(block, NumberedList)
    assert _items(block) == [
        "a", ("b", 1, False), ("c", 2, False), ("d", 1, False), "e", ("f", 1, None), "g",
    ]


def test_markdown_list_boundaries():
    blocks = markdown_to_blocks("- a\n  wrapped\n- b\n1. c\n\nText\n\n4. d\n")
    assert [type(b) for b in blocks] == [BulletList, NumberedList, Paragraph, NumberedList]
    assert blocks[0].items == ["a wrapped", "b"]
    assert blocks[3].start == 4


def test_markdown_tab_indents_and_one_space_slips():
    (block,) = markdown_to_blocks("- a\n\t- b\n - c")
    assert _items(block) == ["a", ("b", 1, None), "c"]


def test_markdown_blockquote():
    blocks = markdown_to_blocks("Intro\n> one\n> two\n>\n> three\n\nAfter")
    assert [type(b) for b in blocks] == [Paragraph, Quote, Paragraph]
    assert blocks[1].text == "one two\nthree"


def _numbering(doc):
    """Text -> (numbering instance, its start) for every directly numbered paragraph."""
    numbering = doc.part.numbering_part.element
    found = {}
    for para in doc.paragraphs:
        num_pr = para._p.pPr.numPr if para._p.pPr is not None else None
        if num_pr is not None:
            num = numbering.num_having_numId(num_pr.numId.val)
            start = num.find(".//" + qn("w:startOverride")).get(qn("w:val"))
            found[para.text] = (num_pr.numId.val, int(start))
    return found


def test_numbered_lists_restart_and_nested_levels_count_separately(tmp_path):
    doc = _create(tmp_path, blocks=[
        {"type": "numbered_list", "items": [
            "a", {"text": "a1", "level": 1}, "b", {"text": "b1", "level": 1}]},
        {"type": "numbered_list", "items": ["c"], "start": 5},
    ])
    numbers = _numbering(doc)
    assert numbers["a"] == numbers["b"]
    assert len({numbers[k][0] for k in ("a", "a1", "b1", "c")}) == 4
    assert [numbers[k][1] for k in ("a", "a1", "b1", "c")] == [1, 1, 1, 5]


def test_nested_list_styles(tmp_path):
    doc = _create(tmp_path, blocks=[{"type": "bullet_list", "items": [
        "a", {"text": "b", "level": 1}, {"text": "c", "level": 2},
        {"text": "d", "level": 3}, {"text": "e", "level": 0, "numbered": True}]}])
    assert [p.style.name for p in doc.paragraphs] == [
        "List Bullet", "List Bullet 2", "List Bullet 3", "List Bullet 3", "List Number"]
    assert doc.paragraphs[3].paragraph_format.left_indent > 0


def test_quote_block(tmp_path):
    doc = _create(tmp_path, blocks=[{"type": "quote", "text": "First **bold**\nSecond"}])
    assert [(p.style.name, p.text) for p in doc.paragraphs] == [
        ("Quote", "First bold"), ("Quote", "Second")]


def test_lists_and_quotes_survive_a_template_without_those_styles(tmp_path):
    template = Document()
    for style in list(template.styles):
        if style.name.startswith("List") or style.name == "Quote":
            style.element.getparent().remove(style.element)
    template.save(str(tmp_path / "t.docx"))
    outcome = dispatch(
        "create_document",
        {"filename": "a.docx", "blocks": [
            {"type": "numbered_list", "items": ["x", {"text": "y", "level": 1}]},
            {"type": "quote", "text": "q"}]},
        tmp_path,
        templates={"docx": tmp_path / "t.docx"},
    )
    assert outcome["ok"], outcome


def _page_setup(tmp_path):
    path = str(tmp_path / "a.docx")
    outcome = dispatch("read_office_file", {"path": path}, tmp_path)
    return outcome["content"].get("page_setup", {})


def test_page_setup_roundtrip_and_partial_edits(tmp_path):
    setup = {"header": "Acme", "footer": "Secret", "page_numbers": True, "watermark": "DRAFT & <co>"}
    body = [{"type": "paragraph", "text": "x"}]
    doc = _create(tmp_path, blocks=body, **setup)
    assert _page_setup(tmp_path) == setup
    fields = [e.text.strip() for e in doc.sections[0].footer._element.iter(qn("w:instrText"))]
    assert fields == ["PAGE", "NUMPAGES"]

    _edit(tmp_path, {"op": "set_page_setup", "watermark": "FINAL"})
    assert _page_setup(tmp_path) == {**setup, "watermark": "FINAL"}
    _edit(tmp_path, {"op": "set_page_setup", "page_numbers": False, "header": "New"})
    assert _page_setup(tmp_path) == {"header": "New", "footer": "Secret", "watermark": "FINAL"}
    _edit(tmp_path, {"op": "set_page_setup", "header": "", "footer": "", "watermark": ""})
    assert _page_setup(tmp_path) == {}


def test_page_setup_covers_first_page_and_later_sections(tmp_path):
    template = Document()
    template.sections[0].different_first_page_header_footer = True
    later = template.add_section()
    later.header.is_linked_to_previous = False
    template.save(str(tmp_path / "t.docx"))
    dispatch(
        "create_document",
        {"filename": "a.docx", "header": "H", "blocks": [{"type": "paragraph", "text": "x"}]},
        tmp_path,
        templates={"docx": tmp_path / "t.docx"},
    )
    first, second = Document(str(tmp_path / "a.docx")).sections
    assert first.header.paragraphs[0].text == "H"
    assert first.first_page_header.paragraphs[0].text == "H"
    assert second.header.paragraphs[0].text == "H"


def test_plain_documents_get_no_header_parts(tmp_path):
    doc = _create(tmp_path, blocks=[{"type": "paragraph", "text": "x"}])
    assert doc.sections[0].header.is_linked_to_previous
    assert doc.sections[0].footer.is_linked_to_previous


# --- edits --------------------------------------------------------------------


def _outline(doc):
    return [
        child.tag.rpartition("}")[2] if child.tag != qn("w:p")
        else "".join(t.text for t in child.iter(qn("w:t")))
        for child in doc.element.body
        if child.tag != qn("w:sectPr")
    ]


def _letters(tmp_path):
    return _create(tmp_path, blocks=[{"type": "paragraph", "text": t} for t in "abcd"])


def test_indexes_refer_to_the_file_as_read(tmp_path):
    _letters(tmp_path)
    doc = _edit(
        tmp_path,
        {"op": "delete_paragraph", "index": 0},
        {"op": "insert_blocks", "index": 1, "position": "before", "blocks": [
            {"type": "heading", "text": "H"}, {"type": "table", "headers": ["T"]}]},
        {"op": "insert_blocks", "index": 1, "blocks": [
            {"type": "bullet_list", "items": ["x", "y"]}]},
        {"op": "set_paragraph", "index": 3, "text": "**D**!"},
        {"op": "delete_paragraph", "index": 2},
    )
    assert _outline(doc) == ["H", "tbl", "b", "x", "y", "D!"]
    assert doc.paragraphs[-1].runs[0].bold


def test_editing_a_deleted_paragraph_fails_and_leaves_the_file_alone(tmp_path):
    _letters(tmp_path)
    before = (tmp_path / "a.docx").read_bytes()
    outcome = dispatch("edit_document", {"path": str(tmp_path / "a.docx"), "edits": [
        {"op": "delete_paragraph", "index": 0},
        {"op": "set_paragraph", "index": 0, "text": "z"}]}, tmp_path)
    assert outcome["ok"] is False and "deleted" in outcome["error"]
    assert (tmp_path / "a.docx").read_bytes() == before


def test_style_paragraph(tmp_path):
    _letters(tmp_path)
    doc = _edit(tmp_path, {"op": "style_paragraph", "index": 1, "style": "heading 2",
                           "align": "center", "color": "#c00", "size": 20, "italic": True})
    para = doc.paragraphs[1]
    assert para.style.name == "Heading 2" and para.alignment == 1
    font = para.runs[0].font
    assert (str(font.color.rgb), font.size.pt, font.italic) == ("CC0000", 20, True)

    outcome = dispatch("edit_document", {"path": str(tmp_path / "a.docx"), "edits": [
        {"op": "style_paragraph", "index": 1, "style": "Fancy"}]}, tmp_path)
    assert "no paragraph style 'Fancy'" in outcome["error"]


def _table_text(doc):
    return [[c.text for c in row.cells] for row in doc.tables[0].rows]


def test_edit_table(tmp_path):
    _create(tmp_path, blocks=[{"type": "table", "headers": ["K", "V"],
                               "rows": [["a", "1"], ["b", "2"], ["c", "3"]]}])
    doc = _edit(tmp_path, {"op": "edit_table", "table": 0,
                           "set_cells": [{"row": 1, "column": 1, "text": "**9**"}],
                           "add_rows": [["new", "5"], ["short"]], "add_before_row": 2,
                           "delete_rows": [3]})
    assert _table_text(doc) == [["K", "V"], ["a", "9"], ["new", "5"], ["short", ""], ["b", "2"]]
    rows = doc.tables[0].rows
    assert rows[1].cells[1].paragraphs[0].runs[0].bold
    assert not rows[2].cells[1].paragraphs[0].runs[0].bold


def test_edit_table_appended_rows_continue_the_stripes(tmp_path):
    _create(tmp_path, blocks=[{"type": "table", "headers": ["K"], "rows": [["a"], ["b"]]}])
    doc = _edit(tmp_path, {"op": "edit_table", "table": 0, "add_rows": [["c"], ["d"]]})
    shaded = ["w:shd" in row._tr.xml for row in doc.tables[0].rows]
    assert shaded == [True, False, True, False, True]


def test_edit_table_errors(tmp_path):
    _create(tmp_path, blocks=[{"type": "table", "headers": ["K"], "rows": [["a"]]}])
    path = str(tmp_path / "a.docx")
    for change, message in (
        ({"set_cells": [{"row": 5, "column": 0, "text": "x"}]}, "row 5 out of range"),
        ({"set_cells": [{"row": 0, "column": 5, "text": "x"}]}, "column 5 out of range"),
        ({"add_rows": [["a", "b"]]}, "has 2 cells"),
        ({"delete_rows": [0, 1]}, "every row"),
        ({}, "needs set_cells"),
    ):
        edit = {"op": "edit_table", "table": 0, **change}
        outcome = dispatch("edit_document", {"path": path, "edits": [edit]}, tmp_path)
        assert outcome["ok"] is False and message in outcome["error"]


def test_read_shows_table_rows_and_position(tmp_path):
    _create(tmp_path, blocks=[{"type": "paragraph", "text": "p"},
                              {"type": "table", "headers": ["K"], "rows": [["a"]]}])
    path = str(tmp_path / "a.docx")
    (table,) = dispatch("read_office_file", {"path": path}, tmp_path)["content"]["tables"]
    assert table == {"index": 0, "after_paragraph": 0, "total_rows": 2, "rows": [["K"], ["a"]]}
