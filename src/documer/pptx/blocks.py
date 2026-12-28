"""Blocks: text, bullets, charts, tables and KPI cards that fill whatever box they get.

Ready-made slides and build-your-own slides are both made of these, so a fix to one is a
fix to all of them.
"""

from __future__ import annotations

import re
from collections.abc import Sequence
from dataclasses import dataclass, field
from typing import TYPE_CHECKING, Any

from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from ..measure import LINE_HEIGHT, Paragraph, fit_paragraphs, lines, width
from ..templates import Rendered
from ..values import Format
from . import charts
from .writing import Style, bottom_line, write

if TYPE_CHECKING:
    from .deck import Deck

Box = tuple[float, float, float, float]  # left, top, width, height in inches
GAP = 0.3
_NUMERIC = re.compile(r"[-+(]?[$€£₹¥]?[\d.,]+[)%xKMB]*")


@dataclass
class Block:
    where: str
    placed: bool = field(default=False, init=False)

    def draw(self, deck: Deck, slide: Any, box: Box) -> None:
        raise NotImplementedError


@dataclass
class TextBlock(Block):
    """Paragraphs or bullets, with an optional heading."""

    items: list[tuple[Rendered, int]]  # text and level: 0 is a paragraph, 1-2 are bullets
    heading: Rendered | None = None
    sizes: tuple[int, int] = (20, 14)

    GAP = 9.0  # points between paragraphs

    def _fit(self, box: Box) -> tuple[int, int]:
        paragraphs = [
            Paragraph(text.text, indent=20.0 * level, scale=0.9 if level == 2 else 1)
            for text, level in self.items
        ]
        if self.heading:
            paragraphs.insert(0, Paragraph(self.heading.text, bold=True))
        return fit_paragraphs(paragraphs, box[2] * 72, box[3] * 72, self.sizes, self.GAP)

    def largest(self, box: Box) -> int:
        return self._fit(box)[0]

    def draw(self, deck: Deck, slide: Any, box: Box, size: int | None = None) -> None:
        theme, gap = deck.theme, self.GAP
        best, over = self._fit(box)
        size = min(best, size or best)
        if over:
            deck._overflow(self.where, self.items[-1][0].text, over, self.sizes[1])
        parts = []
        if self.heading:
            parts.append((self.heading, Style(size, True, theme.accent)))
        for text, level in self.items:
            own = round(size * (0.9 if level == 2 else 1))
            style = Style(own, False, theme.ink, gap, level > 0, 20.0 * level)
            parts.append((text, style))
        deck._put(deck._box(slide, box, "Text"), parts)


@dataclass
class KpiBlock(Block):
    label: Rendered
    figure: Rendered
    comment: Rendered | None = None

    INSET = 0.28

    @classmethod
    def _inset_y(cls, high: float) -> float:
        """Short cards get less padding, so a row of them still fits above a big chart."""
        return min(cls.INSET, max(0.08, high * 0.12))

    def largest(self, box: Box, commented: bool) -> int:
        """Largest figure size that keeps this card on one line and inside its box."""
        inner, high = (box[2] - 2 * self.INSET) * 72, (box[3] - 2 * self._inset_y(box[3])) * 72
        for size in range(54, 19, -1):
            if lines(self.figure.text, size, inner, True) == 1:
                if self._height(size, inner, commented) <= high:
                    return size
        return 0

    @staticmethod
    def _small(size: int) -> tuple[int, int]:
        label = max(12, min(16, round(size * 0.35)))
        return label, max(12, label - 2)

    def _height(self, size: int, inner: float, commented: bool) -> float:
        label, small = self._small(size)
        total = lines(self.label.text, label, inner) * label + size
        if commented:
            total += lines(self.comment.text if self.comment else "", small, inner) * small + 5
        return total * LINE_HEIGHT + 5

    def draw(
        self, deck: Deck, slide: Any, box: Box, size: int | None = None, commented: bool = False
    ) -> None:
        commented = commented or self.comment is not None
        size = self.largest(box, commented) if size is None else size
        if not size:
            deck._note(
                "TEXT_OVERFLOW",
                self.where,
                self.figure.text[:40],
                "The card is too small. Use fewer cards in the row or shorter text.",
            )
            size = 20
        theme = deck.theme
        card = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, *(Inches(side) for side in box))
        card.name = "KPI card"
        card.shadow.inherit = False
        card.fill.solid()
        card.fill.fore_color.rgb = RGBColor.from_string(theme.surface)
        card.line.fill.background()
        deck._frame(card, self.INSET, MSO_ANCHOR.MIDDLE)
        card.text_frame.margin_top = card.text_frame.margin_bottom = Inches(self._inset_y(box[3]))
        label, small = self._small(size)
        parts = [
            (self.label, Style(label, False, theme.muted)),
            (self.figure, Style(size, True, theme.accent, before=5)),
        ]
        if commented:  # a blank line where missing, so figures line up across a row
            parts.append(
                (self.comment or Rendered("\u00a0"), Style(small, False, theme.muted, before=5))
            )
        deck._put(card, parts)


@dataclass
class ChartBlock(Block):
    data: charts.ChartData
    kind: str
    fmt: Format
    alt: str

    def draw(self, deck: Deck, slide: Any, box: Box) -> None:
        frame = charts.add_chart(
            slide, self.data, self.kind, self.fmt, deck.theme, box, self.alt or self.where
        )
        frame.name = "Chart"
        deck._charts[(slide.slide_id, frame.shape_id)] = self.data


@dataclass
class TableBlock(Block):
    headers: list[Rendered]
    rows: list[list[Rendered]]

    PAD_X, PAD_Y = 0.12, 0.05
    SIZES = (16, 11)

    def _widths(self, size: int, total: float) -> list[float]:
        """Column widths in points: what the text needs, then stretched or squeezed to fit."""
        pad = 2 * self.PAD_X * 72 + 1
        columns = list(zip(self.headers, *self.rows, strict=True))
        want = [
            max(width(c.text, size, i == 0) for i, c in enumerate(column)) + pad
            for column in columns
        ]
        if sum(want) <= total:
            spare = (total - sum(want)) / len(want)
            return [each + spare for each in want]
        # Too wide: keep every column at least as wide as its longest word, share the rest
        least = [
            max(width(w, size, i == 0) for i, c in enumerate(col) for w in c.text.split() or [""])
            + pad
            for col in columns
        ]
        if sum(least) >= total:
            return [each * total / sum(least) for each in least]
        ratio = (total - sum(least)) / (sum(want) - sum(least))
        return [low + (high - low) * ratio for low, high in zip(least, want, strict=True)]

    def _heights(self, size: int, widths: list[float]) -> list[float]:
        pad_x, pad_y = 2 * self.PAD_X * 72, 2 * self.PAD_Y * 72
        return [
            max(
                lines(cell.text, size, wide - pad_x, index == 0)
                for cell, wide in zip(row, widths, strict=True)
            )
            * size
            * LINE_HEIGHT
            + pad_y
            for index, row in enumerate([self.headers, *self.rows])
        ]

    def draw(self, deck: Deck, slide: Any, box: Box) -> None:
        room, high = box[2] * 72, box[3] * 72
        for size in range(self.SIZES[0], self.SIZES[1] - 1, -1):
            widths = self._widths(size, room)
            heights = self._heights(size, widths)
            if sum(heights) <= high:
                break
        else:
            fits, used = -1, 0.0
            for each in heights:
                used += each
                fits += used <= high
            deck._note(
                "TABLE_OVERFLOW",
                self.where,
                f"{len(self.rows)} rows",
                f"About {max(fits, 0)} rows fit. Filter the rows or split across slides.",
            )
        stretch = min(1.5, high / sum(heights)) if sum(heights) <= high else 1
        theme = deck.theme
        frame = slide.shapes.add_table(
            len(self.rows) + 1,
            len(self.headers),
            *(Inches(side) for side in box[:3]),
            Pt(sum(heights) * stretch),
        )
        frame.name = "Table"
        table = frame.table
        table.horz_banding = False
        style = table._tbl.tblPr.find("{*}tableStyleId")
        style.text = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"  # No Style, No Grid
        for column, wide in zip(table.columns, widths, strict=True):
            column.width = Pt(wide)
        numeric = [
            all(_NUMERIC.fullmatch(c.text.strip()) or not c.text.strip() for c in column)
            for column in zip(*self.rows, strict=True)
        ]
        for r, (row, tall) in enumerate(zip([self.headers, *self.rows], heights, strict=True)):
            table.rows[r].height = Pt(tall * stretch)
            for c, text in enumerate(row):
                cell = table.cell(r, c)
                cell.margin_left = cell.margin_right = Inches(self.PAD_X)
                cell.margin_top = cell.margin_bottom = Inches(self.PAD_Y)
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                if r == 0:
                    cell.fill.solid()
                    cell.fill.fore_color.rgb = RGBColor.from_string(theme.surface)
                else:
                    cell.fill.background()
                align = PP_ALIGN.RIGHT if numeric[c] else PP_ALIGN.LEFT
                paint = Style(size, r == 0, theme.ink, align=align)
                bound = write(cell, [(text, paint)], theme.font)
                deck._bound[(slide.slide_id, frame.shape_id, f"{r},{c}")] = bound
                bottom_line(cell, theme.rule, 1.5 if r == 0 else 0.75)


@dataclass
class Stack(Block):
    """Blocks on top of each other, for use inside a row."""

    blocks: list[Block]
    heights: list[float]

    def draw(self, deck: Deck, slide: Any, box: Box) -> None:
        left, top, wide, high = box
        for block, share in zip(self.blocks, split(high, self.heights), strict=True):
            block.draw(deck, slide, (left, top, wide, share))
            top += share + GAP


def split(total: float, weights: Sequence[float]) -> list[float]:
    """Divide a length by weight, leaving gaps between the parts."""
    usable = total - GAP * (len(weights) - 1)
    return [usable * weight / sum(weights) for weight in weights]


def draw_row(
    deck: Deck, slide: Any, blocks: Sequence[Block], widths: Sequence[float], box: Box
) -> None:
    left, top, wide, high = box
    boxes = []
    for share in split(wide, widths):
        boxes.append((left, top, share, high))
        left += share + GAP
    cards = [(b, x) for b, x in zip(blocks, boxes, strict=True) if isinstance(b, KpiBlock)]
    commented = any(card.comment for card, _ in cards)
    size = min((card.largest(x, commented) for card, x in cards), default=0)
    # Text side by side should be one size too
    texts = [(b, x) for b, x in zip(blocks, boxes, strict=True) if isinstance(b, TextBlock)]
    text_size = min((text.largest(x) for text, x in texts), default=None)
    for block, place in zip(blocks, boxes, strict=True):
        if isinstance(block, KpiBlock):
            block.draw(deck, slide, place, size, commented)
        elif isinstance(block, TextBlock):
            block.draw(deck, slide, place, text_size)
        else:
            block.draw(deck, slide, place)
