from __future__ import annotations

import copy
from pathlib import Path

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

from ..markdown import markdown_to_blocks, split_inline
from ..schemas import (
    BulletList,
    DocumentSpec,
    Heading,
    Image,
    ListItem,
    Markdown,
    NumberedList,
    PageBreak,
    Paragraph,
    Quote,
    Table,
)
from ..theme import DEFAULT_THEME, Theme
from .page_setup import apply_page_setup

# (size pt, theme color, space before pt) per heading style in the default theme.
_HEADING_STYLES = {
    "Heading 1": (16, "accent_deep", 18),
    "Heading 2": (13, "accent_deep", 14),
    "Heading 3": (11.5, "ink", 12),
    "Heading 4": (11, "ink_secondary", 10),
}

_LIST_INDENT = Inches(0.25)
_MAX_LIST_STYLE = 3  # Word ships 'List Bullet' to 'List Bullet 3'


def render_document(
    spec: DocumentSpec,
    out_dir: Path,
    template: Path | None = None,
    theme: Theme = DEFAULT_THEME,
) -> Path:
    from . import output_path

    doc = Document(str(template)) if template else Document()
    styled = template is None  # never restyle a user-provided brand template
    if styled:
        _apply_theme(doc, theme)
    if spec.title:
        para = doc.add_heading(spec.title, 0)
        if styled:
            _add_rule(para, "bottom", theme.accent, size=12, space=4)

    for block in spec.blocks:
        add_block(doc, block, styled, theme)
    apply_page_setup(doc, spec)

    path = output_path(out_dir, spec.filename, ".docx")
    doc.save(str(path))
    return path


def _apply_theme(doc: Document, theme: Theme) -> None:
    styles = doc.styles
    normal = styles["Normal"]
    normal.font.name = "Calibri"  # pin: unset, the body falls back to a serif
    normal.font.size = Pt(11)
    normal.font.color.rgb = RGBColor.from_string(theme.ink)
    normal.paragraph_format.space_after = Pt(8)
    normal.paragraph_format.line_spacing = 1.15

    title = styles["Title"]
    title.font.name = "Calibri"
    title.font.size = Pt(26)
    title.font.bold = True
    title.font.color.rgb = RGBColor.from_string(theme.accent_deep)

    for name, (size, color, space_before) in _HEADING_STYLES.items():
        style = styles[name]
        style.font.name = "Calibri"
        style.font.size = Pt(size)
        style.font.bold = True
        style.font.color.rgb = RGBColor.from_string(getattr(theme, color))
        style.paragraph_format.space_before = Pt(space_before)
        style.paragraph_format.space_after = Pt(4)

    styles["Caption"].font.color.rgb = RGBColor.from_string(theme.ink_secondary)

    quote = styles["Quote"]
    quote.font.color.rgb = RGBColor.from_string(theme.ink_secondary)
    quote.paragraph_format.left_indent = Inches(0.3)

    for name in ("Header", "Footer"):
        styles[name].font.size = Pt(9)
        styles[name].font.color.rgb = RGBColor.from_string(theme.ink_secondary)


def add_block(doc: Document, block, styled: bool, theme: Theme = DEFAULT_THEME) -> None:
    """Append one content block to an open document (used by render and edit)."""
    if isinstance(block, Heading):
        doc.add_heading(block.text, block.level)
    elif isinstance(block, Paragraph):
        add_inline(doc.add_paragraph(), block.text)
    elif isinstance(block, (BulletList, NumberedList)):
        _add_list(doc, block)
    elif isinstance(block, Quote):
        _add_quote(doc, block, styled, theme)
    elif isinstance(block, Table):
        _add_table(doc, block, styled, theme)
    elif isinstance(block, Image):
        image_path = Path(block.path)
        if not image_path.is_file():
            raise FileNotFoundError(f"image not found: {block.path}")
        width = Inches(block.width_inches) if block.width_inches else None
        doc.add_picture(str(image_path), width=width)
        if block.caption:
            doc.add_paragraph(block.caption, style="Caption")
    elif isinstance(block, Markdown):
        for sub_block in markdown_to_blocks(block.text):
            add_block(doc, sub_block, styled, theme)
    elif isinstance(block, PageBreak):
        doc.add_page_break()


def add_inline(para, text: str, look=None) -> list:
    """Append text to a paragraph, turning inline **bold**/*italic*/`code`
    into runs instead of leaking the markers. Returns the created runs.

    `look` is an optional run-properties element every run starts from.
    """
    runs = []
    for kind, part in split_inline(text):
        run = para.add_run(part)
        if look is not None:
            run._r.insert(0, copy.deepcopy(look))
        if kind == "bold":
            run.bold = True
        elif kind == "italic":
            run.italic = True
        elif kind == "code":
            run.font.name = "Courier New"
        runs.append(run)
    return runs


def set_inline(para, text: str) -> None:
    """Replace a paragraph's text, keeping the look most of it had."""
    main_run = max(para.runs, key=lambda run: len(run.text), default=None)
    look = main_run._r.rPr if main_run is not None else None
    para.clear()
    add_inline(para, text, look)


# --- lists --------------------------------------------------------------------


def _add_list(doc: Document, block: BulletList | NumberedList) -> None:
    numbered_list = isinstance(block, NumberedList)
    # The numbering instance in use at each open level. Word numbers every
    # 'List Number' paragraph as one run through the document, so each new
    # list needs its own instance to start over.
    open_numbering: dict[int, int | None] = {}
    level = 0

    for i, item in enumerate(block.items):
        if isinstance(item, str):
            item = ListItem(text=item)
        numbered = numbered_list if item.numbered is None else item.numbered
        # An item can only be one level deeper than the one above it.
        level = min(item.level, level + 1) if i else 0
        open_numbering = {k: v for k, v in open_numbering.items() if k <= level}

        para = _list_paragraph(doc, "List Number" if numbered else "List Bullet", level)
        add_inline(para, item.text)
        if not numbered:
            open_numbering.pop(level, None)
            continue
        if level not in open_numbering:
            start = block.start if numbered_list and level == 0 else 1
            open_numbering[level] = _restart_numbering(doc, para, start)
        elif open_numbering[level] is not None:
            _set_num_id(para, open_numbering[level])


def _list_paragraph(doc: Document, base: str, level: int):
    """A list paragraph in the deepest matching style the document has."""
    names = {s.name for s in doc.styles if s.type == WD_STYLE_TYPE.PARAGRAPH}
    for depth in range(min(level + 1, _MAX_LIST_STYLE), 0, -1):
        name = base if depth == 1 else f"{base} {depth}"
        if name in names:
            para = doc.add_paragraph(style=name)
            if depth <= level:  # deeper than the styles go
                para.paragraph_format.left_indent = (level + 1) * _LIST_INDENT
                para.paragraph_format.first_line_indent = -_LIST_INDENT
            return para
    para = doc.add_paragraph()  # a template without list styles
    para.paragraph_format.left_indent = (level + 1) * _LIST_INDENT
    return para


def _restart_numbering(doc: Document, para, start: int) -> int | None:
    """Give a paragraph a fresh numbering instance counting from `start`."""
    num_pr = None
    style = para.style
    while style is not None and num_pr is None:
        p_pr = style.element.pPr
        num_pr = p_pr.numPr if p_pr is not None else None
        style = style.base_style
    if num_pr is None or num_pr.numId is None:
        return None  # the template's list style carries no numbering
    numbering = doc.part.numbering_part.element
    abstract_id = numbering.num_having_numId(num_pr.numId.val).abstractNumId.val
    num = numbering.add_num(abstract_id)
    num.add_lvlOverride(ilvl=0).add_startOverride(start)
    _set_num_id(para, num.numId)
    return num.numId


def _set_num_id(para, num_id: int) -> None:
    num_pr = para._p.get_or_add_pPr().get_or_add_numPr()
    num_pr.get_or_add_ilvl().val = 0
    num_pr.get_or_add_numId().val = num_id


# --- quotes and tables --------------------------------------------------------


def _add_quote(doc: Document, block: Quote, styled: bool, theme: Theme) -> None:
    has_style = any(s.name == "Quote" for s in doc.styles)
    for text in filter(None, (line.strip() for line in block.text.splitlines())):
        para = doc.add_paragraph(style="Quote" if has_style else None)
        if not has_style:
            para.paragraph_format.left_indent = Inches(0.3)
        add_inline(para, text)
        if styled:
            _add_rule(para, "left", theme.axis_line, size=18, space=10)


def _add_table(doc: Document, block: Table, styled: bool, theme: Theme) -> None:
    table = doc.add_table(rows=1, cols=len(block.headers))
    if not styled:
        table.style = "Table Grid"
    for i, header in enumerate(block.headers):
        cell = table.rows[0].cells[i]
        for run in add_inline(cell.paragraphs[0], header):
            run.bold = True
            if styled:
                run.font.color.rgb = RGBColor.from_string("FFFFFF")
        if styled:
            _shade_cell(cell, theme.accent_deep)
    for r, row in enumerate(block.rows):
        cells = table.add_row().cells
        for i, value in enumerate(row[: len(block.headers)]):
            add_inline(cells[i].paragraphs[0], value)
        if styled and r % 2 == 1:
            for cell in cells:
                _shade_cell(cell, theme.row_band)
    if styled:
        _set_table_borders(table, theme)


# --- low-level OOXML helpers (python-docx has no API for these) --------------


def _add_rule(paragraph, edge: str, color: str, size: int, space: int) -> None:
    """Draw a line along one edge of a paragraph; size is eighths of a point."""
    p_pr = paragraph._p.get_or_add_pPr()
    borders = OxmlElement("w:pBdr")
    line = OxmlElement(f"w:{edge}")
    line.set(qn("w:val"), "single")
    line.set(qn("w:sz"), str(size))
    line.set(qn("w:space"), str(space))
    line.set(qn("w:color"), color)
    borders.append(line)
    # Schema order: borders come before spacing, indents, and alignment.
    p_pr.insert_element_before(
        borders,
        "w:shd", "w:tabs", "w:suppressAutoHyphens", "w:spacing", "w:ind",
        "w:contextualSpacing", "w:jc", "w:outlineLvl", "w:rPr", "w:sectPr",
    )


def _shade_cell(cell, fill: str) -> None:
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:fill"), fill)
    cell._tc.get_or_add_tcPr().append(shd)


def _set_table_borders(table, theme: Theme) -> None:
    """Horizontal hairlines only - no vertical grid - for a clean, open look."""
    tbl_pr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    # The schema fixes this edge order.
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        if edge in ("bottom", "insideH"):
            el.set(qn("w:val"), "single")
            el.set(qn("w:sz"), "4")
            el.set(qn("w:color"), theme.gridline)
        else:
            el.set(qn("w:val"), "none")
        borders.append(el)
    tbl_pr.insert_element_before(
        borders, "w:shd", "w:tblLayout", "w:tblCellMar", "w:tblLook"
    )
