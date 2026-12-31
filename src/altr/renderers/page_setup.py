"""Headers, footers, page numbers, and watermarks for Word documents."""

from __future__ import annotations

from itertools import count

from docx.enum.text import WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Length

from ..schemas import PageSetup

# Word finds and removes its own watermarks by this shape-name prefix.
_WATERMARK_ID = "PowerPlusWaterMarkObject"

_WATERMARK_XML = """\
<w:r {ns} xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office">
  <w:rPr><w:noProof/></w:rPr>
  <w:pict>
    <v:shapetype id="_x0000_t136" coordsize="21600,21600" o:spt="136" adj="10800"
        path="m@7,l@8,m@5,21600l@6,21600e">
      <v:formulas>
        <v:f eqn="sum #0 0 10800"/><v:f eqn="prod #0 2 1"/><v:f eqn="sum 21600 0 @1"/>
        <v:f eqn="sum 0 0 @2"/><v:f eqn="sum 21600 0 @3"/><v:f eqn="if @0 @3 0"/>
        <v:f eqn="if @0 21600 @1"/><v:f eqn="if @0 0 @2"/><v:f eqn="if @0 @4 21600"/>
        <v:f eqn="mid @5 @6"/><v:f eqn="mid @8 @5"/><v:f eqn="mid @7 @8"/>
        <v:f eqn="mid @6 @7"/><v:f eqn="sum @6 0 @5"/>
      </v:formulas>
      <v:path textpathok="t" o:connecttype="custom"
          o:connectlocs="@9,0;@10,10800;@11,21600;@12,10800" o:connectangles="270,180,90,0"/>
      <v:textpath on="t" fitshape="t"/>
      <v:handles><v:h position="#0,bottomRight" xrange="6629,14971"/></v:handles>
      <o:lock v:ext="edit" text="t" shapetype="t"/>
    </v:shapetype>
    <v:shape type="#_x0000_t136" o:allowincell="f" fillcolor="silver" stroked="f">
      <v:fill opacity=".5"/>
      <v:textpath/>
    </v:shape>
  </w:pict>
</w:r>"""


def apply_page_setup(doc, setup: PageSetup) -> None:
    """Apply the fields that are set; None leaves a part alone and an empty
    string clears it."""
    shape_numbers = count(1)
    # _own_parts creates missing parts, so only ask for the ones being set.
    sets_header = setup.header is not None or setup.watermark is not None
    sets_footer = setup.footer is not None or setup.page_numbers is not None
    for i, section in enumerate(doc.sections):
        if sets_header:
            for header in _own_parts(section, "header", is_first=i == 0):
                if setup.header is not None:
                    _set_text(header, setup.header)
                if setup.watermark is not None:
                    number = next(shape_numbers)
                    _set_watermark(header, setup.watermark, section, number)
        if sets_footer:
            for footer in _own_parts(section, "footer", is_first=i == 0):
                _set_footer(footer, setup, section)


def read_page_setup(doc) -> dict:
    """The current values, in the same shape the edit op takes."""
    section = doc.sections[0]
    header, footer = section.header, section.footer
    watermark = next(iter(_watermarks(header)), None)
    setup = {
        "header": header.paragraphs[0].text.strip() if header.paragraphs else "",
        "footer": _footer_text(footer),
        "page_numbers": _has_page_field(footer),
        "watermark": watermark.find(".//" + _V + "textpath[@string]").get("string")
        if watermark is not None
        else "",
    }
    return {k: v for k, v in setup.items() if v}


def _own_parts(section, kind: str, is_first: bool):
    """The headers (or footers) this section defines itself. Sections that
    inherit from the previous one are covered by it."""
    parts = [getattr(section, kind)]
    if section.different_first_page_header_footer:
        parts.append(getattr(section, f"first_page_{kind}"))
    if section._document_part.settings.odd_and_even_pages_header_footer:
        parts.append(getattr(section, f"even_page_{kind}"))
    for part in parts:
        if is_first or not part.is_linked_to_previous:
            part.is_linked_to_previous = False
            yield part


def _first_paragraph(part):
    return part.paragraphs[0] if part.paragraphs else part.add_paragraph()


def _set_text(part, text: str) -> None:
    """Replace the visible text, leaving a watermark in place."""
    for para in part.paragraphs:
        for child in list(para._p):
            if child.tag != qn("w:pPr") and not _holds_watermark(child):
                para._p.remove(child)
    if text:
        _first_paragraph(part).add_run(text)


def _set_footer(footer, setup: PageSetup, section) -> None:
    text = _footer_text(footer) if setup.footer is None else setup.footer
    numbers = (
        _has_page_field(footer) if setup.page_numbers is None else setup.page_numbers
    )
    _set_text(footer, text)
    if not numbers:
        return
    para = _first_paragraph(footer)
    # One right-aligned stop at the margin, in place of the style's own stops.
    stops = para.paragraph_format.tab_stops
    stops.clear_all()
    right = section.page_width - section.left_margin - section.right_margin
    for stop in para.style.paragraph_format.tab_stops:
        if stop.position != right:
            stops.add_tab_stop(stop.position, WD_TAB_ALIGNMENT.CLEAR)
    stops.add_tab_stop(right, WD_TAB_ALIGNMENT.RIGHT)
    para.add_run("\tPage ")
    _add_field(para, "PAGE")
    para.add_run(" of ")
    _add_field(para, "NUMPAGES")


def _footer_text(footer) -> str:
    if not footer.paragraphs:
        return ""
    para = footer.paragraphs[0]
    text = para.text
    return (text.rpartition("\t")[0] if _has_page_field(footer) else text).strip()


def _has_page_field(footer) -> bool:
    return any("PAGE" in (el.text or "") for el in footer._element.iter(qn("w:instrText")))


def _add_field(para, instruction: str) -> None:
    """A live Word field; the '1' is what shows until Word recalculates."""
    for kind, text in (
        ("begin", None), ("instr", instruction), ("separate", None), ("text", "1"), ("end", None),
    ):
        run = para.add_run()
        if kind == "text":
            run.text = text
        elif kind == "instr":
            el = OxmlElement("w:instrText")
            el.set(qn("xml:space"), "preserve")
            el.text = f" {text} "
            run._r.append(el)
        else:
            el = OxmlElement("w:fldChar")
            el.set(qn("w:fldCharType"), kind)
            run._r.append(el)


# --- watermark ----------------------------------------------------------------

_V = "{urn:schemas-microsoft-com:vml}"


def _holds_watermark(run) -> bool:
    return any(
        _WATERMARK_ID in (shape.get("id") or "") for shape in run.iter(_V + "shape")
    )


def _watermarks(header) -> list:
    return [r for r in header._element.iter(qn("w:r")) if _holds_watermark(r)]


def _set_watermark(header, text: str, section, number: int) -> None:
    for run in _watermarks(header):
        run.getparent().remove(run)
    text = text.strip()
    if not text:
        return
    # Fit the rotated text inside the margins, at roughly a letter's proportions.
    usable = Length(section.page_width - section.left_margin - section.right_margin).pt
    width = min(usable, len(text) * 66)
    height = min(width / max(len(text), 1) * 1.7, usable / 3)
    run = parse_xml(_WATERMARK_XML.format(ns=nsdecls("w")))
    shape = run.find(".//" + _V + "shape")
    shape.set("id", f"{_WATERMARK_ID}{number}")
    shape.set(
        "style",
        "position:absolute;margin-left:0;margin-top:0;"
        f"width:{width:.0f}pt;height:{height:.0f}pt;rotation:315;z-index:-251658752;"
        "mso-position-horizontal:center;mso-position-horizontal-relative:margin;"
        "mso-position-vertical:center;mso-position-vertical-relative:margin",
    )
    textpath = shape.find(_V + "textpath")
    textpath.set("style", 'font-family:"Calibri";font-size:1pt')
    textpath.set("string", text)
    _first_paragraph(header)._p.append(run)
