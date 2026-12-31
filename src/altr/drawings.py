"""Carry charts, images, and shapes through a spreadsheet edit untouched.

openpyxl reads charts into its own model and writes them back without the
parts it doesn't know: Excel's chart styles, newer chart types, text boxes,
and shapes. So the editor lets openpyxl handle the cells only, then puts the
original drawing parts back into the saved file.
"""

from __future__ import annotations

import io
import posixpath
import re
import zipfile
from dataclasses import dataclass, field
from pathlib import Path

from lxml import etree

from .rows import RowShift

_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
_TYPES = "http://schemas.openxmlformats.org/package/2006/content-types"
_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"

_CONTENT_TYPES = "[Content_Types].xml"
_WORKBOOK = "xl/workbook.xml"
_APP = "docProps/app.xml"
_EMU_PER_ROW = 190500  # a default 15 pt row

# Elements that must come after <drawing> in a worksheet part.
_AFTER_DRAWING = {
    "legacyDrawing", "legacyDrawingHF", "drawingHF", "picture", "oleObjects",
    "controls", "webPublishItems", "tableParts", "extLst",
}

_PARSER = etree.XMLParser(resolve_entities=False, no_network=True)


def _parse(data: bytes):
    return etree.fromstring(data, _PARSER)


def _serialize(root) -> bytes:
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


class _Package:
    """An OOXML zip held in memory, with just enough relationship handling."""

    def __init__(self, data: bytes) -> None:
        with zipfile.ZipFile(io.BytesIO(data)) as z:
            self.parts = {info.filename: z.read(info) for info in z.infolist()}

    def save(self) -> bytes:
        buffer = io.BytesIO()
        with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as z:
            for name, data in self.parts.items():
                z.writestr(name, data)
        return buffer.getvalue()

    @staticmethod
    def rels_name(part: str) -> str:
        folder, name = posixpath.split(part)
        return posixpath.join(folder, "_rels", name + ".rels")

    def rels(self, part: str):
        data = self.parts.get(self.rels_name(part))
        if data is None:
            return etree.Element(f"{{{_PKG_REL}}}Relationships", nsmap={None: _PKG_REL})
        return _parse(data)

    def target(self, part: str, rel) -> str | None:
        """The part a relationship points to; None for external links."""
        if rel.get("TargetMode") == "External":
            return None
        joined = posixpath.join("/" + posixpath.dirname(part), rel.get("Target"))
        name = posixpath.normpath(joined).lstrip("/")
        return name if name in self.parts else None

    def drawing_of(self, sheet_part: str) -> str | None:
        element = _parse(self.parts[sheet_part]).find(f"{{{_MAIN}}}drawing")
        if element is None:
            return None
        rel_id = element.get(f"{{{_REL}}}id")
        for rel in self.rels(sheet_part):
            if rel.get("Id") == rel_id:
                return self.target(sheet_part, rel)
        return None

    def sheets(self) -> dict[str, str]:
        """Sheet name -> part name."""
        targets = {
            rel.get("Id"): self.target(_WORKBOOK, rel) for rel in self.rels(_WORKBOOK)
        }
        found = {}
        for sheet in _parse(self.parts[_WORKBOOK]).iter(f"{{{_MAIN}}}sheet"):
            if part := targets.get(sheet.get(f"{{{_REL}}}id")):
                found[sheet.get("name")] = part
        return found

    def content_type(self, part: str) -> str | None:
        root = _parse(self.parts[_CONTENT_TYPES])
        for override in root.iter(f"{{{_TYPES}}}Override"):
            if override.get("PartName").lower() == "/" + part.lower():
                return override.get("ContentType")
        extension = part.rpartition(".")[2].lower()
        for default in root.iter(f"{{{_TYPES}}}Default"):
            if default.get("Extension").lower() == extension:
                return default.get("ContentType")
        return None

    def set_content_type(self, part: str, content_type: str | None) -> None:
        """Declare a part's type, or with None forget the part."""
        root = _parse(self.parts[_CONTENT_TYPES])
        for override in list(root.iter(f"{{{_TYPES}}}Override")):
            if override.get("PartName") == "/" + part:
                root.remove(override)
        if content_type:
            override = etree.SubElement(root, f"{{{_TYPES}}}Override")
            override.set("PartName", "/" + part)
            override.set("ContentType", content_type)
        self.parts[_CONTENT_TYPES] = _serialize(root)

    def add(self, like: str, data: bytes, content_type: str | None) -> str:
        """Add a part under the first free number for its kind of name."""
        stem, extension = posixpath.splitext(like)
        stem = re.sub(r"\d+$", "", stem)
        number = 1
        while f"{stem}{number}{extension}" in self.parts:
            number += 1
        name = f"{stem}{number}{extension}"
        self.parts[name] = data
        self.set_content_type(name, content_type)
        return name

    def remove(self, part: str) -> None:
        self.parts.pop(part, None)
        self.parts.pop(self.rels_name(part), None)
        self.set_content_type(part, None)


@dataclass
class SheetDrawing:
    """The drawing layer of one sheet in the original file."""

    part: str
    root: object
    is_worksheet: bool

    def bottom_row(self) -> int:
        """1-based row just below the lowest chart or picture."""
        bottom = 0
        for anchor in self.root:
            start = anchor.find(f"{{{_XDR}}}from/{{{_XDR}}}row")
            end = anchor.find(f"{{{_XDR}}}to/{{{_XDR}}}row")
            extent = anchor.find(f"{{{_XDR}}}ext")
            if end is not None:
                bottom = max(bottom, int(end.text) + 1)
            elif start is not None and extent is not None:
                rows = -(-int(extent.get("cy")) // _EMU_PER_ROW)
                bottom = max(bottom, int(start.text) + rows)
        return bottom + 1

    def shift(self, shift: RowShift) -> None:
        """Move what sits below the inserted or deleted rows along with them."""
        for anchor in self.root:
            start = anchor.find(f"{{{_XDR}}}from/{{{_XDR}}}row")
            if start is None or int(start.text) + 1 < shift.at:
                continue
            row = int(start.text)
            moved = max(row + shift.count, shift.at - 1) - row
            for element in anchor.iter(f"{{{_XDR}}}row"):
                element.text = str(int(element.text) + moved)


@dataclass
class Drawings:
    """Every drawing in a workbook, ready to be put back after an edit."""

    package: _Package
    by_sheet: dict[str, SheetDrawing]
    shifts: list[RowShift] = field(default_factory=list)

    @classmethod
    def read(cls, path: Path) -> Drawings:
        package = _Package(path.read_bytes())
        by_sheet = {}
        for name, sheet_part in package.sheets().items():
            if drawing := package.drawing_of(sheet_part):
                by_sheet[name] = SheetDrawing(
                    drawing,
                    _parse(package.parts[drawing]),
                    is_worksheet="/worksheets/" in sheet_part,
                )
        return cls(package, by_sheet)

    def shift(self, shift: RowShift) -> None:
        self.shifts.append(shift)
        if drawing := self.by_sheet.get(shift.sheet):
            drawing.shift(shift)

    def restore(self, saved: bytes) -> bytes:
        """Put the original drawings into a workbook openpyxl just saved. Its
        sheets may already hold new charts, which are kept as well."""
        if not self.by_sheet:
            return saved
        target = _Package(saved)
        sheets = target.sheets()
        for name, drawing in self.by_sheet.items():
            if name in sheets:
                self._restore_sheet(target, sheets[name], drawing)
        _copy_app_version(self.package, target)
        return target.save()

    def _restore_sheet(
        self, target: _Package, sheet_part: str, drawing: SheetDrawing
    ) -> None:
        rels = self._copy_rels(target, drawing.part, copied={})
        current = target.drawing_of(sheet_part)
        if current:
            if drawing.is_worksheet:
                _merge_new_charts(target, current, drawing.root, rels)
            else:  # a chart sheet: openpyxl wrote its own copy of the chart
                for rel in target.rels(current):
                    if copy := target.target(current, rel):
                        target.remove(copy)
            target.remove(current)

        content_type = self.package.content_type(drawing.part)
        part = target.add(drawing.part, _serialize(drawing.root), content_type)
        if len(rels):
            target.parts[target.rels_name(part)] = _serialize(rels)
        _link_drawing(target, sheet_part, part, replaces=current)

    def _copy_rels(self, target: _Package, part: str, copied: dict[str, str]):
        """A part's relationships, with everything they point to copied over."""
        rels = self.package.rels(part)
        for rel in rels:
            source = self.package.target(part, rel)
            if source is None:
                continue
            if source not in copied:
                data = self.package.parts[source]
                if rel.get("Type").endswith(("/chart", "/chartEx")):
                    data = self._shift_chart(data)
                name = target.add(source, data, self.package.content_type(source))
                copied[source] = name
                nested = self._copy_rels(target, source, copied)
                if len(nested):
                    target.parts[target.rels_name(name)] = _serialize(nested)
            rel.set("Target", "/" + copied[source])
        return rels

    def _shift_chart(self, data: bytes) -> bytes:
        if not self.shifts:
            return data
        root = _parse(data)
        for element in root.iter("{*}f"):
            if element.text:
                formula = "=" + element.text
                for shift in self.shifts:
                    formula = shift.formula(formula, home_sheet="", grow=True)
                element.text = formula[1:]
        return _serialize(root)


def _copy_app_version(source: _Package, target: _Package) -> None:
    """Keep the record of which program wrote the file. LibreOffice reads chart
    options the file leaves out differently depending on it."""
    if _APP not in source.parts or _APP not in target.parts:
        return
    original, saved = _parse(source.parts[_APP]), _parse(target.parts[_APP])
    for tag in ("{*}Application", "{*}AppVersion"):
        old, new = original.find(tag), saved.find(tag)
        if old is not None and new is not None:
            new.text = old.text
    target.parts[_APP] = _serialize(saved)


def _merge_new_charts(target: _Package, current: str, root, rels) -> None:
    """Move the charts openpyxl just wrote into the original drawing."""
    renamed = {}
    for i, rel in enumerate(target.rels(current), start=1):
        renamed[rel.get("Id")] = new_id = f"rIdNew{i}"
        part = target.target(current, rel)
        rel.set("Id", new_id)
        if part:
            rel.set("Target", "/" + part)
        rels.append(rel)
    shape_ids = [int(el.get("id")) for el in root.iter("{*}cNvPr")]
    next_shape_id = max(shape_ids, default=0) + 1
    for anchor in _parse(target.parts[current]):
        for element in anchor.iter("{*}cNvPr"):
            element.set("id", str(next_shape_id))
            element.set("name", f"Chart {next_shape_id}")
            next_shape_id += 1
        for element in anchor.iter():
            for attribute, value in element.attrib.items():
                if attribute.startswith(f"{{{_REL}}}") and value in renamed:
                    element.set(attribute, renamed[value])
        root.append(anchor)


def _link_drawing(
    target: _Package, sheet_part: str, drawing_part: str, replaces: str | None
) -> None:
    rels = target.rels(sheet_part)
    if replaces:
        folder = "/" + posixpath.dirname(sheet_part)
        for rel in rels:
            pointed = posixpath.normpath(posixpath.join(folder, rel.get("Target")))
            if pointed == "/" + replaces:
                rel.set("Target", "/" + drawing_part)
    else:
        rel = etree.SubElement(rels, f"{{{_PKG_REL}}}Relationship")
        rel.set("Id", "rIdDrawing")
        rel.set("Type", _REL + "/drawing")
        rel.set("Target", "/" + drawing_part)

        root = _parse(target.parts[sheet_part])
        element = etree.Element(f"{{{_MAIN}}}drawing", nsmap={"r": _REL})
        element.set(f"{{{_REL}}}id", "rIdDrawing")
        position = next(
            (
                i
                for i, child in enumerate(root)
                if isinstance(child.tag, str)
                and etree.QName(child).localname in _AFTER_DRAWING
            ),
            len(root),
        )
        root.insert(position, element)
        target.parts[sheet_part] = _serialize(root)
    target.parts[target.rels_name(sheet_part)] = _serialize(rels)
