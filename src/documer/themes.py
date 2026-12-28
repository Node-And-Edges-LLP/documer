"""Colours. Every text colour is tested for readable contrast on its background."""

from __future__ import annotations

from dataclasses import dataclass


@dataclass(frozen=True)
class Theme:
    name: str
    paper: str  # slide background
    ink: str  # titles and body text
    muted: str  # labels and captions
    accent: str  # headline figures
    surface: str  # cards and table headers
    rule: str  # thin lines
    band: str  # background of section slides, with white text
    series: tuple[str, ...]  # chart colours, in order
    font: str = "Arial"  # must stay Arial while widths.json only covers Arial


THEMES = {
    "ledger": Theme(
        name="ledger",
        paper="FFFFFF",
        ink="1B2733",
        muted="5B6875",
        accent="0B5C7D",
        surface="F1F4F6",
        rule="CBD3DA",
        band="0B5C7D",
        series=("0B5C7D", "D08A1D", "5F8A5B", "8C5A7A", "7A8794", "B5533C"),
    ),
    "evening": Theme(
        name="evening",
        paper="161B22",
        ink="F2F0EB",
        muted="A9B1BC",
        accent="F0B45A",
        surface="232B36",
        rule="3D4754",
        band="7A3E1D",
        series=("F0B45A", "6FB3C8", "9CC08B", "D98C8C", "B9A3D6", "8D99A6"),
    ),
}


def get(name: str) -> Theme:
    if name not in THEMES:
        raise ValueError(f"Unknown theme {name!r}. Themes: {list(THEMES)}")
    return THEMES[name]
