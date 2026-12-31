"""Read and edit existing Office files.

The editing tools mirror the create tools: the model sends a validated spec,
altr applies it. `read_office` gives the model the current content (with
paragraph/slide indexes) so its edits can reference real positions.

Editing is restricted to files inside the working directory or the output
directory, so the model can only touch documents the user is working with.
"""

from __future__ import annotations

import copy
import io
import warnings
from pathlib import Path

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
from openpyxl.utils import range_boundaries
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE, PP_PLACEHOLDER

from .drawings import Drawings
from .renderers.docx import add_block, set_inline
from .renderers.page_setup import apply_page_setup, read_page_setup
from .renderers.pptx import add_slide, set_font
from .renderers.xlsx import CHART_ROWS, add_chart_to_sheet, write_sheet
from .rows import (
    append_rows,
    check_formula,
    delete_rows,
    insert_rows,
    short_totals,
)
from .schemas import (
    AddChart,
    AddSheet,
    AppendBlocks,
    AppendRows,
    AppendSlides,
    BulletPoint,
    DeleteParagraph,
    DeleteRows,
    DeleteSlide,
    EditDocumentSpec,
    EditPresentationSpec,
    EditSpreadsheetSpec,
    EditTable,
    FormatCells,
    InsertBlocks,
    InsertRows,
    InsertSlides,
    ReplaceSlideText,
    ReplaceText,
    SetBullets,
    SetCells,
    SetPageSetup,
    SetParagraph,
    SetSlideTitle,
    StyleParagraph,
    StyleSlideText,
)
from .theme import DEFAULT_THEME, Theme

_READ_ROW_CAP = 60  # rows per sheet shown to the model
_READ_TEXT_CAP = 300  # characters per paragraph/cell shown to the model
_FORMAT_CELL_CAP = 100_000  # cells one format_cells edit may touch

# Placeholders that are not a slide's body text.
_FURNITURE = {
    PP_PLACEHOLDER.DATE,
    PP_PLACEHOLDER.FOOTER,
    PP_PLACEHOLDER.SLIDE_NUMBER,
}


def resolve_existing(path_str: str, out_dir: Path) -> Path:
    """Resolve a model-supplied path, allowing only existing office files
    inside the working directory or the output directory."""
    path = Path(path_str).resolve()
    if path.suffix.lower() not in (".docx", ".xlsx", ".pptx"):
        raise ValueError(f"not an editable office file: {path_str}")
    if not path.is_file():
        raise FileNotFoundError(f"file not found: {path_str}")
    allowed = (Path.cwd().resolve(), Path(out_dir).resolve())
    if not any(path == base or base in path.parents for base in allowed):
        raise ValueError(
            f"refusing to touch {path_str}: outside the working and output directories"
        )
    return path


# --- read ---------------------------------------------------------------------


def read_office(path: Path) -> dict:
    """A compact JSON view of a file's content, sized for model context."""
    kind = path.suffix.lower()
    if kind == ".docx":
        return _read_docx(path)
    if kind == ".xlsx":
        return _read_xlsx(path)
    return _read_pptx(path)


def _clip(text: str) -> str:
    return text if len(text) <= _READ_TEXT_CAP else text[: _READ_TEXT_CAP] + "..."


def _read_docx(path: Path) -> dict:
    doc = Document(str(path))
    content = {
        "type": "document",
        "paragraphs": [
            {"index": i, "style": p.style.name, "text": _clip(p.text)}
            for i, p in enumerate(doc.paragraphs)
        ],
        "tables": [
            {
                "index": i,
                "after_paragraph": _paragraphs_before(t),
                "total_rows": len(t.rows),
                "rows": [
                    [_clip(cell.text) for cell in row.cells]
                    for row in t.rows[:_READ_ROW_CAP]
                ],
            }
            for i, t in enumerate(doc.tables)
        ],
    }
    if page_setup := read_page_setup(doc):
        content["page_setup"] = page_setup
    return content


def _paragraphs_before(table) -> int | None:
    """Index of the paragraph a table follows; None if it opens the document."""
    count = sum(1 for _ in table._tbl.itersiblings(qn("w:p"), preceding=True))
    return count - 1 if count else None


def _read_xlsx(path: Path) -> dict:
    wb = _load_workbook(path)
    sheets = []
    for ws in wb.worksheets:
        rows = {}  # by Excel row number, so the model never has to count
        total_rows = ws.max_row  # asking iter_rows for more would create them
        shown = min(total_rows, _READ_ROW_CAP)
        for number, row in enumerate(ws.iter_rows(max_row=shown, values_only=True), 1):
            if any(value is not None for value in row):
                rows[str(number)] = [
                    _clip(v) if isinstance(v, str) else v for v in row
                ]
        sheets.append(
            {
                "name": ws.title,
                "rows_shown": shown,
                "total_rows": total_rows,
                "rows": rows,
                "charts": len(ws._charts),
            }
        )
    return {"type": "spreadsheet", "sheets": sheets}


def _read_pptx(path: Path) -> dict:
    prs = Presentation(str(path))
    slides = []
    for i, slide in enumerate(prs.slides):
        texts = [
            _clip(sh.text)
            for sh in slide.shapes
            if sh.has_text_frame and sh.text.strip()
        ]
        slides.append(
            {
                "index": i,
                "title": texts[0] if texts else "",
                "texts": texts[1:],
                "has_chart": any(sh.has_chart for sh in slide.shapes),
            }
        )
    return {"type": "presentation", "slides": slides}


def _load_workbook(path: Path):
    with warnings.catch_warnings():
        # openpyxl warns about shapes it cannot read; Drawings keeps those.
        warnings.simplefilter("ignore", UserWarning)
        return load_workbook(str(path))


# --- edit: documents ----------------------------------------------------------


def edit_document(
    spec: EditDocumentSpec, path: Path, theme: Theme = DEFAULT_THEME
) -> dict:
    doc = Document(str(path))
    # Indexes refer to the file as the model read it, whatever earlier edits do.
    paragraphs = doc.paragraphs
    tables = [_TableEditor(table) for table in doc.tables]
    for edit in spec.edits:
        if isinstance(edit, AppendBlocks):
            _append_blocks(doc, edit.blocks, theme)
        elif isinstance(edit, InsertBlocks):
            anchor = _at(paragraphs, edit.index, "paragraph")._p
            new = _append_blocks(doc, edit.blocks, theme)
            if edit.position == "before":
                for element in new:
                    anchor.addprevious(element)
            else:
                for element in reversed(new):
                    anchor.addnext(element)
        elif isinstance(edit, ReplaceText):
            for para in _all_paragraphs(doc):
                _replace_in_paragraph(para, edit.find, edit.replace)
        elif isinstance(edit, SetParagraph):
            set_inline(_at(paragraphs, edit.index, "paragraph"), edit.text)
        elif isinstance(edit, StyleParagraph):
            _style_paragraph(doc, _at(paragraphs, edit.index, "paragraph"), edit)
        elif isinstance(edit, DeleteParagraph):
            p = _at(paragraphs, edit.index, "paragraph")._p
            p.getparent().remove(p)
        elif isinstance(edit, EditTable):
            _at(tables, edit.table, "table").apply(edit)
        elif isinstance(edit, SetPageSetup):
            apply_page_setup(doc, edit)
    doc.save(str(path))
    return {"ok": True, "file": str(path)}


def _at(items: list, index: int, kind: str):
    """Look up a paragraph, table, or slide by the index the model read."""
    if index >= len(items):
        raise ValueError(f"{kind} index {index} out of range (file has {len(items)})")
    item = items[index]
    element = getattr(item, "_p", None)
    if element is not None and element.getparent() is None:
        raise ValueError(f"{kind} {index} was deleted by an earlier edit")
    return item


def _append_blocks(doc, blocks, theme: Theme) -> list:
    """Add blocks at the end of the document; returns the new XML elements."""
    before = set(doc.element.body)
    for block in blocks:
        # styled=False: respect the existing document's own look
        add_block(doc, block, styled=False, theme=theme)
    return [element for element in doc.element.body if element not in before]


def _style_paragraph(doc, para, edit: StyleParagraph) -> None:
    if edit.style:
        styles = [s.name for s in doc.styles if s.type == WD_STYLE_TYPE.PARAGRAPH]
        by_lower = {name.lower(): name for name in styles}
        if edit.style.lower() not in by_lower:
            raise ValueError(f"no paragraph style {edit.style!r} (has {styles})")
        para.style = by_lower[edit.style.lower()]
    if edit.align:
        para.alignment = getattr(WD_ALIGN_PARAGRAPH, edit.align.upper())
    for run in para.runs:
        if edit.bold is not None:
            run.bold = edit.bold
        if edit.italic is not None:
            run.italic = edit.italic
        if edit.size is not None:
            run.font.size = Pt(edit.size)
        if edit.color is not None:
            run.font.color.rgb = RGBColor.from_string(edit.color)


class _TableEditor:
    """Edits one Word table by the row numbers it had when it was read."""

    def __init__(self, table) -> None:
        self.table = table
        self.rows = list(table.rows)

    def apply(self, edit: EditTable) -> None:
        if edit.add_rows:
            before = None
            if edit.add_before_row is not None and edit.add_before_row < len(self.rows):
                before = self._row(edit.add_before_row)._tr
            for values in edit.add_rows:
                self._add_row(values, before)
        # After add_rows, so new rows don't pick up the look of new cell text.
        for change in edit.set_cells:
            cells = self._row(change.row).cells
            if change.column >= len(cells):
                raise ValueError(
                    f"column {change.column} out of range (table has {len(cells)})"
                )
            _set_cell_text(cells[change.column], change.text)
        for index in set(edit.delete_rows):
            tr = self._row(index)._tr
            tr.getparent().remove(tr)
        if not len(self.table.rows):
            raise ValueError("cannot delete every row of a table")

    def _row(self, index: int):
        if index >= len(self.rows):
            raise ValueError(f"row {index} out of range (table has {len(self.rows)})")
        row = self.rows[index]
        if row._tr.getparent() is None:
            raise ValueError(f"row {index} was deleted by an earlier edit")
        return row

    def _add_row(self, values: list[str], before) -> None:
        current = list(self.table.rows)
        position = len(current)
        if before is not None:
            position = next(i for i, row in enumerate(current) if row._tr is before)
        # Copy a body row so shading and alignment carry over: two rows up
        # keeps zebra stripes going, and row 0 is the header.
        source = next((i for i in (position - 2, position - 1, position)
                       if 1 <= i < len(current)), None)
        if source is None:
            row = self.table.add_row()
        else:
            tr = copy.deepcopy(current[source]._tr)
            current[-1]._tr.addnext(tr)
            row = self.table.rows[-1]
        if before is not None:
            before.addprevious(row._tr)
        if len(values) > len(row.cells):
            raise ValueError(
                f"row {values} has {len(values)} cells, the table has {len(row.cells)}"
            )
        for i, cell in enumerate(row.cells):
            _set_cell_text(cell, values[i] if i < len(values) else "")


def _set_cell_text(cell, text: str) -> None:
    for extra in cell.paragraphs[1:]:
        extra._p.getparent().remove(extra._p)
    set_inline(cell.paragraphs[0], text)


def _all_paragraphs(doc):
    yield from doc.paragraphs
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                yield from cell.paragraphs


def _replace_in_paragraph(para, find: str, replace: str) -> None:
    if find not in para.text:
        return
    for run in para.runs:  # run-level first: keeps formatting
        if find in run.text:
            run.text = run.text.replace(find, replace)
    if find in para.text:  # the match spans runs: rebuild the paragraph text
        para.text = para.text.replace(find, replace)


# --- edit: spreadsheets -------------------------------------------------------


def edit_spreadsheet(
    spec: EditSpreadsheetSpec, path: Path, theme: Theme = DEFAULT_THEME
) -> dict:
    drawings = Drawings.read(path)
    wb = _load_workbook(path)
    # From here on openpyxl only holds charts added by this edit; the existing
    # ones go back in, byte for byte, when the file is saved.
    for ws in wb.worksheets:
        ws._charts, ws._images = [], []

    for edit in spec.edits:
        if isinstance(edit, AddSheet):
            write_sheet(wb, edit.sheet, theme)
            continue
        ws = _worksheet(wb, edit.sheet)
        if isinstance(edit, SetCells):
            for ref, value in edit.cells.items():
                cell = ws[ref]
                check_formula(ws, cell.row, cell.column, value)
                cell.value = value
        elif isinstance(edit, AppendRows):
            append_rows(ws, edit.rows)
        elif isinstance(edit, (InsertRows, DeleteRows)):
            if isinstance(edit, InsertRows):
                shift = insert_rows(wb, ws, edit.before_row, edit.rows)
            else:
                shift = delete_rows(wb, ws, edit.first_row, edit.count)
            drawings.shift(shift)
            _shift_new_charts(wb, shift)
        elif isinstance(edit, FormatCells):
            _format_cells(ws, edit)
        elif isinstance(edit, AddChart):
            existing = drawings.by_sheet.get(ws.title)
            below = existing.bottom_row() + 1 if existing else 2
            add_chart_to_sheet(
                ws, edit.chart, theme, anchor_row=below + len(ws._charts) * CHART_ROWS
            )

    buffer = io.BytesIO()
    wb.save(buffer)
    path.write_bytes(drawings.restore(buffer.getvalue()))
    result = {"ok": True, "file": str(path)}
    warnings_found = short_totals(wb)
    if lost := _unsupported_features(drawings):
        warnings_found.append(
            f"the xlsx editor cannot keep {' or '.join(lost)}; they were removed. "
            "Tell the user."
        )
    if warnings_found:
        result["warning"] = " ".join(warnings_found)
    return result


def _worksheet(wb, name: str):
    if not name and len(wb.worksheets) == 1:
        return wb.worksheets[0]
    for ws in wb.worksheets:
        if ws.title.lower() == name.lower():
            return ws
    raise ValueError(
        f"no sheet named {name!r} (has {[ws.title for ws in wb.worksheets]})"
    )


def _format_cells(ws, edit: FormatCells) -> None:
    first_col, first_row, last_col, last_row = range_boundaries(edit.range)
    first_col, first_row = first_col or 1, first_row or 1
    last_col, last_row = last_col or ws.max_column, last_row or ws.max_row
    if (last_col - first_col + 1) * (last_row - first_row + 1) > _FORMAT_CELL_CAP:
        raise ValueError(f"range {edit.range} is too large to format")
    font_changes = {
        key: value
        for key, value in (
            ("b", edit.bold), ("i", edit.italic), ("sz", edit.size), ("color", edit.color)
        )
        if value is not None
    }
    for row in ws.iter_rows(first_row, last_row, first_col, last_col):
        for cell in row:
            if font_changes:
                font = copy.copy(cell.font)
                for key, value in font_changes.items():
                    setattr(font, key, value)
                cell.font = font
            if edit.fill:
                cell.fill = PatternFill("solid", start_color=edit.fill)
            if edit.number_format:
                cell.number_format = edit.number_format


def _shift_new_charts(wb, shift) -> None:
    """Row changes also apply to charts added earlier in the same edit."""
    for ws in wb.worksheets:
        for chart in ws._charts:
            for series in chart.series:
                for source in (series.tx, series.cat, series.val):
                    for ref in (
                        getattr(source, "strRef", None), getattr(source, "numRef", None)
                    ):
                        if ref is not None and ref.f:
                            ref.f = shift.formula("=" + ref.f, ws.title, grow=True)[1:]


def _unsupported_features(drawings: Drawings) -> list[str]:
    parts = drawings.package.parts
    lost = []
    if any(b"sparklineGroup" in parts[p] for p in drawings.package.sheets().values()):
        lost.append("sparklines")
    if any(name.startswith("xl/slicers/") for name in parts):
        lost.append("slicers")
    return lost


# --- edit: presentations ------------------------------------------------------


def edit_presentation(
    spec: EditPresentationSpec,
    path: Path,
    theme: Theme = DEFAULT_THEME,
    styled: bool = True,
) -> dict:
    prs = Presentation(str(path))
    # Indexes refer to the file as the model read it, whatever earlier edits do.
    slides = list(prs.slides)
    deleted: set[int] = set()

    def slide_at(index: int):
        slide = _at(slides, index, "slide")
        if index in deleted:
            raise ValueError(f"slide {index} was deleted by an earlier edit")
        return slide

    for edit in spec.edits:
        if isinstance(edit, AppendSlides):
            for slide_spec in edit.slides:
                add_slide(prs, slide_spec, is_first=False, styled=styled, theme=theme)
        elif isinstance(edit, InsertSlides):
            anchor = _slide_entry(prs, slide_at(edit.before))
            for i, slide_spec in enumerate(edit.slides):
                new = add_slide(
                    prs,
                    slide_spec,
                    is_first=edit.before == 0 and i == 0,
                    styled=styled,
                    theme=theme,
                )
                anchor.addprevious(_slide_entry(prs, new))
        elif isinstance(edit, DeleteSlide):
            entry = _slide_entry(prs, slide_at(edit.index))
            prs.part.drop_rel(entry.rId)
            entry.getparent().remove(entry)
            deleted.add(edit.index)
            # Close the gap in part names, or the next new slide reuses one.
            prs.part.rename_slide_parts([e.rId for e in prs.slides._sldIdLst])
        elif isinstance(edit, SetSlideTitle):
            _set_slide_text(
                _slide_text(slide_at(edit.index), edit.index, "title"),
                [BulletPoint(text=edit.title)],
            )
        elif isinstance(edit, SetBullets):
            bullets = [
                b if isinstance(b, BulletPoint) else BulletPoint(text=b)
                for b in edit.bullets
            ]
            _set_slide_text(
                _slide_text(slide_at(edit.index), edit.index, "body"), bullets
            )
        elif isinstance(edit, StyleSlideText):
            frame = _slide_text(slide_at(edit.index), edit.index, edit.target)
            for para in frame.paragraphs:
                set_font(para, edit.size, edit.color, edit.bold, edit.italic)
        elif isinstance(edit, ReplaceSlideText):
            for slide in prs.slides:
                for para in _slide_paragraphs(slide.shapes):
                    _replace_in_pptx_paragraph(para, edit.find, edit.replace)
    if not len(prs.slides):
        raise ValueError("cannot delete every slide of a deck")
    prs.save(str(path))
    return {"ok": True, "file": str(path)}


def _slide_entry(prs, slide):
    """The slide's entry in the deck's running order."""
    return next(e for e in prs.slides._sldIdLst if e.id == slide.slide_id)


def _slide_text(slide, index: int, target: str):
    """The text frame of a slide's title or body placeholder."""
    if target == "title":
        shape = slide.shapes.title
    else:
        title = slide.shapes.title
        shape = next(
            (
                p
                for p in slide.placeholders
                if p.has_text_frame
                and (title is None or p.shape_id != title.shape_id)
                and p.placeholder_format.type not in _FURNITURE
            ),
            None,
        )
    if shape is None:
        raise ValueError(f"slide {index} has no {target} text")
    return shape.text_frame


def _set_slide_text(frame, bullets: list[BulletPoint]) -> None:
    """Replace a text frame's paragraphs, keeping the look each level had."""
    body = frame._txBody
    old = list(frame.paragraphs)
    looks = {}
    for para in reversed(old):  # the first paragraph of a level wins
        looks[para.level] = para._p
    for bullet in bullets:
        p = copy.deepcopy(looks.get(bullet.level, old[0]._p))
        kept = next((child for child in p if child.tag.endswith("}r")), None)
        for child in list(p):
            if child.tag.endswith(("}r", "}br", "}fld")) and child is not kept:
                p.remove(child)
        body.append(p)
        para = frame.paragraphs[-1]
        if para.runs:
            para.runs[0].text = bullet.text
        else:
            para.add_run().text = bullet.text
        para.level = bullet.level
    for para in old:
        body.remove(para._p)


def _slide_paragraphs(shapes):
    """Every paragraph on a slide, including grouped shapes and tables."""
    for shape in shapes:
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from _slide_paragraphs(shape.shapes)
        elif getattr(shape, "has_table", False) and shape.has_table:
            for row in shape.table.rows:
                for cell in row.cells:
                    yield from cell.text_frame.paragraphs
        elif shape.has_text_frame:
            yield from shape.text_frame.paragraphs


def _replace_in_pptx_paragraph(para, find: str, replace: str) -> None:
    text = "".join(run.text for run in para.runs)
    if find not in text:
        return
    for run in para.runs:
        if find in run.text:
            run.text = run.text.replace(find, replace)
    text = "".join(run.text for run in para.runs)
    if find in text and para.runs:  # spans runs: collapse into the first run
        for run in para.runs[1:]:
            run.text = ""
        para.runs[0].text = text.replace(find, replace)
