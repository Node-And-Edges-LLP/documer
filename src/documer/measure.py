"""Predicting how text wraps, from Arial character widths. No PowerPoint needed."""

from __future__ import annotations

import json
import re
import unicodedata
from dataclasses import dataclass
from functools import cache
from importlib.resources import files

LINE_HEIGHT = 1.2  # PowerPoint's single spacing for Arial, slightly generous


@cache
def _widths() -> dict[str, dict[str, int]]:
    return json.loads(files("documer").joinpath("widths.json").read_text(encoding="utf-8"))


def _advance(char: str, table: dict[str, int]) -> int:
    if char in table:
        return table[char]
    if unicodedata.combining(char):
        return 0
    return 1000 if unicodedata.east_asian_width(char) in "WF" else 700  # guess high


def width(text: str, size: float, bold: bool = False) -> float:
    """Width in points."""
    table = _widths()["bold" if bold else "regular"]
    return sum(_advance(char, table) for char in text) * size / 1000


def lines(text: str, size: float, limit: float, bold: bool = False) -> int:
    """How many lines text takes in a box limit points wide."""
    total = 0
    for paragraph in re.split(r"[\n\v]", text):
        total += 1
        used = 0.0
        # Break after spaces and hyphens. Trailing spaces may hang past the edge.
        for chunk in re.findall(r"[^\s-]*-+|[^\s-]+\s*|\s+", paragraph):
            visible = width(chunk.rstrip(), size, bold)
            if used and used + visible > limit:
                total += 1
                used = 0.0
            while visible > limit and len(chunk) > 1:  # a word longer than the line
                cut = 1
                while cut < len(chunk) and width(chunk[: cut + 1], size, bold) <= limit:
                    cut += 1
                if cut >= len(chunk):
                    break
                chunk, total = chunk[cut:], total + 1
                visible = width(chunk.rstrip(), size, bold)
            used += width(chunk, size, bold)
    return total


def fit(
    text: str, width_pt: float, height_pt: float, largest: int, smallest: int, bold: bool = False
) -> tuple[int, int]:
    """Largest size that fits, and how many lines too long it is (0 when it fits)."""
    for size in range(largest, smallest - 1, -1):
        if lines(text, size, width_pt, bold) * size * LINE_HEIGHT <= height_pt:
            return size, 0
    room = int(height_pt // (smallest * LINE_HEIGHT))
    return smallest, lines(text, smallest, width_pt, bold) - room


@dataclass(frozen=True)
class Paragraph:
    text: str
    bold: bool = False
    indent: float = 0  # points
    scale: float = 1  # size relative to the block's main size


def height(paragraphs: list[Paragraph], size: int, limit: float, gap: float) -> float:
    """Height in points of paragraphs separated by gap points."""
    total = gap * (len(paragraphs) - 1)
    for item in paragraphs:
        own = round(size * item.scale)
        total += lines(item.text, own, limit - item.indent, item.bold) * own * LINE_HEIGHT
    return total


def fit_paragraphs(
    paragraphs: list[Paragraph], limit: float, room: float, sizes: tuple[int, int], gap: float
) -> tuple[int, int]:
    """Like fit(), for several paragraphs."""
    largest, smallest = sizes
    for size in range(largest, smallest - 1, -1):
        if height(paragraphs, size, limit, gap) <= room:
            return size, 0
    over = height(paragraphs, smallest, limit, gap) - room
    return smallest, max(1, round(over / (smallest * LINE_HEIGHT)))
