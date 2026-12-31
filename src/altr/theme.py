"""The visual theme shared by all three renderers.

The default is one restrained, brand-neutral scheme: near-black ink, a deep
blue accent, and a colorblind-safe categorical palette for chart series (fixed
slot order - the ordering is the CVD-safety mechanism, so never reshuffle or
cycle it).

`Theme(accent="0F766E")` swaps the accent and derives the darker and lighter
shades from it; `Theme(series=[...])` swaps the chart palette.
"""

from __future__ import annotations

import colorsys
import re

from pydantic import BaseModel, ConfigDict, Field, field_validator, model_validator

# Chart series colors, assigned to series in this exact order.
SERIES = (
    "2A78D6",  # blue
    "1BAF7A",  # aqua
    "EDA100",  # yellow
    "008300",  # green
    "4A3AA7",  # violet
    "E34948",  # red
    "E87BA4",  # magenta
    "EB6834",  # orange
)

ACCENT = "2A78D6"

# The hand-picked shades of the default accent; other accents derive theirs.
_DEFAULT_SHADES = {
    "accent_deep": "184F95",
    "accent_dark": "0D366B",
    "accent_tint": "9EC5F4",
}

_HEX = re.compile(r"^#?([0-9a-fA-F]{3}|[0-9a-fA-F]{6})$")


def normalize_hex(value: str) -> str:
    """'#0af', '0af', '#00aaff' -> '00AAFF'. Raises ValueError otherwise."""
    match = _HEX.match(value.strip()) if isinstance(value, str) else None
    if not match:
        raise ValueError(f"not a hex color: {value!r} (use e.g. '#0F766E')")
    digits = match.group(1)
    if len(digits) == 3:
        digits = "".join(c * 2 for c in digits)
    return digits.upper()


class Theme(BaseModel):
    """Colors for generated files, as hex strings with or without '#'."""

    model_config = ConfigDict(frozen=True, extra="forbid")

    accent: str = Field(ACCENT, description="Structural accent: rules, bars.")
    accent_deep: str = Field("", description="Headings, slide titles, header row fill.")
    accent_dark: str = Field("", description="Backdrop of title slides.")
    accent_tint: str = Field("", description="Light accent on dark backdrops.")
    series: tuple[str, ...] = Field((), description="Chart colors, in series order.")

    ink: str = "1F1F1F"  # body text
    ink_secondary: str = "52514E"  # subtitles, captions
    ink_muted: str = "898781"  # axis labels, footers
    gridline: str = "E1E0D9"  # hairline grid / table borders
    axis_line: str = "C3C2B7"  # chart baselines, rule above total rows
    row_band: str = "F4F4F1"  # zebra fill for table/sheet rows

    @field_validator("*", mode="before")
    @classmethod
    def _hex_values(cls, value):
        if isinstance(value, (list, tuple)):
            return tuple(normalize_hex(v) for v in value)
        return normalize_hex(value) if value else value

    @model_validator(mode="before")
    @classmethod
    def _derive(cls, data):
        data = {k: v for k, v in dict(data).items() if v}
        accent = normalize_hex(data.get("accent", ACCENT))
        shades = _DEFAULT_SHADES if accent == ACCENT else _shades(accent)
        return {**shades, "series": _series_for(accent), **data, "accent": accent}

    def series_color(self, index: int) -> str:
        return self.series[index % len(self.series)]


def _shades(accent: str) -> dict[str, str]:
    """Derive the deep/dark/tint shades, keeping text on them readable."""
    deep = _shade_until(accent, 0.70, lambda c: _contrast(c, "FFFFFF") >= 7)
    dark = _shade_until(accent, 0.50, lambda c: _contrast(c, "FFFFFF") >= 10)
    hue, _, saturation = _to_hls(accent)
    return {
        "accent_deep": deep,
        "accent_dark": dark,
        "accent_tint": _from_hls(hue, 0.82, saturation),
    }


def _shade_until(color: str, scale: float, ok) -> str:
    hue, lightness, saturation = _to_hls(color)
    lightness *= scale
    shade = _from_hls(hue, lightness, saturation)
    while not ok(shade):
        lightness *= 0.95
        shade = _from_hls(hue, lightness, saturation)
    return shade


def _series_for(accent: str) -> tuple[str, ...]:
    """Lead the chart palette with the accent, dropping the default slot that
    looks most like it so two series never share a color."""
    if accent == ACCENT:
        return SERIES
    nearest = min(SERIES, key=lambda c: _distance(c, accent))
    return (accent, *(c for c in SERIES if c != nearest))


def _rgb(color: str) -> tuple[int, int, int]:
    return tuple(int(color[i : i + 2], 16) for i in (0, 2, 4))


def _to_hls(color: str) -> tuple[float, float, float]:
    return colorsys.rgb_to_hls(*(c / 255 for c in _rgb(color)))


def _from_hls(hue: float, lightness: float, saturation: float) -> str:
    rgb = colorsys.hls_to_rgb(hue, lightness, saturation)
    return "".join(f"{round(c * 255):02X}" for c in rgb)


def _distance(a: str, b: str) -> float:
    """'Redmean' distance: cheap and close enough to perceived difference."""
    (r1, g1, b1), (r2, g2, b2) = _rgb(a), _rgb(b)
    mean = (r1 + r2) / 2
    return (
        (2 + mean / 256) * (r1 - r2) ** 2
        + 4 * (g1 - g2) ** 2
        + (2 + (255 - mean) / 256) * (b1 - b2) ** 2
    )


def _contrast(a: str, b: str) -> float:
    """WCAG contrast ratio."""

    def luminance(color: str) -> float:
        channels = [c / 255 for c in _rgb(color)]
        r, g, b = (
            c / 12.92 if c <= 0.04045 else ((c + 0.055) / 1.055) ** 2.4 for c in channels
        )
        return 0.2126 * r + 0.7152 * g + 0.0722 * b

    lighter, darker = sorted((luminance(a), luminance(b)), reverse=True)
    return (lighter + 0.05) / (darker + 0.05)


DEFAULT_THEME = Theme()
