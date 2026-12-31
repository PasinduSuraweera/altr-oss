"""Theme derivation, number format cleanup, and both applied to real files."""

import pytest
from docx import Document
from openpyxl import load_workbook
from pptx import Presentation

from altr import Theme, dispatch
from altr.formats import normalize_number_format
from altr.theme import DEFAULT_THEME, SERIES, _contrast


def test_default_theme_is_unchanged():
    assert DEFAULT_THEME.accent_deep == "184F95"
    assert DEFAULT_THEME.accent_dark == "0D366B"
    assert DEFAULT_THEME.series == SERIES


@pytest.mark.parametrize("accent", ["#0F766E", "#fc0", "000000", "#ffffff", "B91C1C"])
def test_derived_shades_keep_white_text_readable(accent):
    theme = Theme(accent=accent)
    assert _contrast(theme.accent_deep, "FFFFFF") >= 7
    assert _contrast(theme.accent_dark, theme.accent_tint) >= 4.5
    assert theme.series[0] == theme.accent
    assert len(set(theme.series)) == len(SERIES)


def test_theme_accepts_short_hex_and_rejects_names():
    assert Theme(accent="#0af").accent == "00AAFF"
    assert Theme(series=["#111", "222222"]).series == ("111111", "222222")
    with pytest.raises(ValueError, match="not a hex color"):
        Theme(accent="teal")
    with pytest.raises(ValueError):
        Theme(acent="#0F766E")


@pytest.mark.parametrize(
    ("given", "expected"),
    [
        ("$#,##0.00", "$#,##0.00"),
        ("0.0%", "0.0%"),
        ("currency", "$#,##0.00"),
        ("yyyy-mm-dd", "yyyy-mm-dd"),
        ("d mmm yyyy h:mm AM/PM", "d mmm yyyy h:mm AM/PM"),
        ("mm:ss.0", "mm:ss.0"),
        ("0.00E+00", "0.00E+00"),
        ("General", "General"),
        ("#,##0;[Red]-#,##0", "#,##0;[Red]-#,##0"),
        ('#,##0 "kg"', '#,##0 "kg"'),
        ("LKR #,##0", '"LKR" #,##0'),
        ("0.0M", '0.0"M"'),
        ("#,##0 days", '#,##0 "days"'),
        ("Rs. #,##0", '"Rs". #,##0'),
    ],
)
def test_number_formats_are_made_safe_for_excel(given, expected):
    assert normalize_number_format(given) == expected


def test_hopeless_number_format_is_rejected():
    with pytest.raises(ValueError, match="unbalanced"):
        normalize_number_format('0 "kg')


def test_theme_colors_reach_all_three_formats(tmp_path):
    theme = Theme(accent="#0F766E", series=["#0F766E", "#F59E0B"])
    chart = {"kind": "bar", "categories": ["a"], "series": [{"name": "s", "values": [1]}]}
    calls = [
        ("create_document", {"filename": "a.docx", "blocks": [
            {"type": "table", "headers": ["H"], "rows": [["x"]]}]}),
        ("create_spreadsheet", {"filename": "a.xlsx", "sheets": [
            {"name": "S", "columns": [{"header": "K"}, {"header": "V"}], "rows": [["a", 1]],
             "charts": [{"title": "T"}]}]}),
        ("create_presentation", {"filename": "a.pptx", "slides": [
            {"layout": "chart", "title": "T", "chart": chart}]}),
    ]
    for name, args in calls:
        assert dispatch(name, args, tmp_path, theme=theme)["ok"]

    doc = Document(str(tmp_path / "a.docx"))
    assert str(doc.styles["Heading 1"].font.color.rgb) == theme.accent_deep
    assert f'w:fill="{theme.accent_deep}"' in doc.tables[0]._tbl.xml
    ws = load_workbook(str(tmp_path / "a.xlsx"))["S"]
    assert ws["A1"].fill.start_color.rgb.endswith(theme.accent_deep)
    assert ws._charts[0].series[0].graphicalProperties.solidFill.srgbClr == "0F766E"
    slide = Presentation(str(tmp_path / "a.pptx")).slides[0]
    run = slide.shapes.title.text_frame.paragraphs[0].runs[0]
    assert str(run.font.color.rgb) == theme.accent_deep
    series = next(s for s in slide.shapes if s.has_chart).chart.plots[0].series[0]
    assert str(series.format.fill.fore_color.rgb) == "0F766E"


def test_axis_titles_and_number_formats(tmp_path):
    axes = {"x_title": "Month", "y_title": "Revenue", "number_format": "$#,##0"}
    dispatch("create_spreadsheet", {"filename": "a.xlsx", "sheets": [
        {"name": "S",
         "columns": [{"header": "K"}, {"header": "V", "number_format": "LKR #,##0"}],
         "rows": [["a", 1], ["Total", "=SUM(B2:B2)"]],
         "charts": [{"title": "Formatted", **axes}, {"title": "Inherits"},
                    {"kind": "pie", "title": "No axes", **axes}]}]}, tmp_path)
    ws = load_workbook(str(tmp_path / "a.xlsx"))["S"]
    assert ws["B2"].number_format == ws["B3"].number_format == '"LKR" #,##0'
    formatted, inherits, _ = ws._charts
    assert formatted.x_axis.title.tx.rich.p[0].r[0].t == "Month"
    assert formatted.y_axis.title.tx.rich.p[0].r[0].t == "Revenue"
    assert formatted.y_axis.numFmt.formatCode == "$#,##0"
    assert inherits.y_axis.numFmt.formatCode == '"LKR" #,##0'

    chart = {"kind": "line", "categories": ["a"], "series": [{"name": "s", "values": [1]}]}
    dispatch("create_presentation", {"filename": "a.pptx", "slides": [
        {"layout": "chart", "title": "T", "chart": {**chart, **axes}}]}, tmp_path)
    slide = Presentation(str(tmp_path / "a.pptx")).slides[0]
    chart = next(s for s in slide.shapes if s.has_chart).chart
    assert chart.category_axis.axis_title.text_frame.text == "Month"
    assert chart.value_axis.axis_title.text_frame.text == "Revenue"
    assert chart.value_axis.tick_labels.number_format == "$#,##0"
