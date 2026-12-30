"""Charts drawn as vector shapes. Labels use the same formatting as the text."""

from __future__ import annotations

import math
from collections.abc import Callable
from decimal import Decimal
from typing import Any

from reportlab.graphics.shapes import Circle, Drawing, Group, Line, PolyLine, Rect, String
from reportlab.lib.colors import HexColor

from ..content import ChartData
from ..themes import Theme
from ..values import SCALES, Format, Value, money_format
from .fonts import Fonts

SIZE = 8.5  # points, for all chart text
HIGH = 210.0
_STEPS = {"num": "1", "pct": "0.01", "usd": "1", "usd_k": "1E2", "usd_m": "1E5", "usd_b": "1E8"}


def _smallest_step(fmt: Format) -> Decimal:
    """The smallest difference the format can show, so that no two axis labels are equal."""
    if isinstance(fmt, tuple):
        _, unit, places = money_format(fmt)
        return Decimal(SCALES[unit]).scaleb(-places)
    return Decimal(_STEPS[fmt])


def _ticks(numbers: list[Decimal], fmt: Format) -> list[Decimal]:
    """Round axis values that include 0, so bars are never cut off."""
    low, high = min([*numbers, Decimal(0)]), max([*numbers, Decimal(0)])
    raw = max((high - low) / 4, _smallest_step(fmt))
    power = Decimal(1).scaleb(raw.adjusted())
    step = next(power * m for m in (1, 2, 5, 10) if power * m >= raw)
    first, last = math.floor(low / step), max(math.ceil(high / step), 1)
    return [step * i for i in range(first, last + 1)]


class _Plot:
    def __init__(
        self, data: ChartData, fmt: Format, theme: Theme, fonts: Fonts, wide: float, high: float
    ) -> None:
        self.data, self.fmt, self.theme, self.fonts = data, fmt, theme, fonts
        self.drawing = Drawing(wide, high)
        self.series = list(data.series.values())
        numbers = [v.number for column in self.series for v in column if v is not None]
        self.ticks = _ticks(numbers, fmt)
        # Without an axis to read, the plot can end at the data
        self.ends = [min([*numbers, Decimal(0)]), max([*numbers, Decimal(0)])]
        if self.ends[0] == self.ends[1]:
            self.ends = [self.ticks[0], self.ticks[-1]]
        self.top = high - self._legend(wide, high)
        self.widest = max((self.width(self.label(number)) for number in numbers), default=0.0)

    def label(self, number: Decimal) -> str:
        return Value(number, "chart", frozenset()).formatted(self.fmt).text

    def width(self, text: str) -> float:
        return self.fonts.width(text, SIZE)

    def colour(self, index: int) -> Any:
        return HexColor(f"#{self.theme.series[index % len(self.theme.series)]}")

    def add(self, shape: Any) -> None:
        self.drawing.add(shape)

    def line(self, *ends: float) -> None:
        self.add(Line(*ends, strokeColor=HexColor(f"#{self.theme.rule}"), strokeWidth=0.6))

    def text(
        self, x: float, y: float, text: str, anchor: str = "middle", strong: bool = False
    ) -> String:
        colour = HexColor(f"#{self.theme.ink if strong else self.theme.muted}")
        shape = String(x, y, text, fontName=self.fonts.regular, fontSize=SIZE, fillColor=colour)
        shape.textAnchor = anchor
        self.add(shape)
        return shape

    def _legend(self, wide: float, high: float) -> float:
        """Draw the legend and return the height it takes."""
        if len(self.series) < 2:
            return 14.0
        left, y = 0.0, high - 10
        for index, name in enumerate(self.data.series):
            name = self.cut(name, wide - 14)
            need = self.width(name) + 28
            if left and left + need > wide:
                left, y = 0.0, y - 13
            self.add(Rect(left, y, 7, 7, fillColor=self.colour(index), strokeColor=None))
            self.text(left + 11, y, name, "start")
            left += need
        return high - y + 18

    def cut(self, text: str, limit: float) -> str:
        if self.width(text) <= limit:
            return text
        # Cut the middle: names in one chart often differ only at the end
        for keep in range(len(text) - 1, 1, -1):
            short = f"{text[: keep - keep // 2].rstrip()}...{text[-(keep // 2) :].lstrip()}"
            if self.width(short) <= limit:
                return short
        return "..."

    def wrap(self, text: str, limit: float) -> list[str] | None:
        """Up to three lines, or None when it doesn't fit."""
        rows: list[str] = []
        for word in text.split():
            if rows and self.width(f"{rows[-1]} {word}") <= limit:
                rows[-1] += f" {word}"
            else:
                rows.append(word)
        fits = len(rows) <= 3 and all(self.width(row) <= limit for row in rows)
        return rows if fits else None


def _scale(ticks: list[Decimal], start: float, end: float) -> Callable[[Any], float]:
    low, high = float(ticks[0]), float(ticks[-1])
    return lambda number: start + (float(number) - low) / (high - low) * (end - start)


def _bars(plot: _Plot) -> None:
    """Horizontal bars, first row at the top."""
    names, wide = plot.data.categories, plot.drawing.width
    gutter = min(max((plot.width(name) for name in names), default=0) + 8, wide * 0.35)
    slot = (plot.top - 16) / len(names)
    thick = slot * 0.72 / len(plot.series)
    labelled = thick >= SIZE
    negative = plot.ends[0] < 0
    room = plot.widest + 6 if labelled else 12
    ends = plot.ends if labelled else plot.ticks
    at = _scale(ends, gutter + (room if negative else 0), wide - room)
    if not labelled:
        for tick in plot.ticks:
            plot.line(at(tick), 14, at(tick), plot.top)
            plot.text(at(tick), 3, plot.label(tick))
    every = math.ceil(SIZE / slot)
    for row, name in enumerate(names):
        middle = plot.top - slot * (row + 0.5)
        if row % every == 0:
            plot.text(gutter - 6, middle - 3, plot.cut(name, gutter - 8), "end")
        for index, column in enumerate(plot.series):
            value = column[row]
            if value is None:
                continue
            y = middle + thick * (len(plot.series) / 2 - index - 1)
            left, right = sorted((at(0), at(value.number)))
            fill = plot.colour(index)
            plot.add(Rect(left, y, right - left, thick * 0.94, fillColor=fill, strokeColor=None))
            if labelled:
                below = value.number < 0
                x = left - 4 if below else right + 4
                text, side = plot.label(value.number), "end" if below else "start"
                plot.text(x, y + thick / 2 - 3, text, side, True)
    plot.line(at(0), 14, at(0), plot.top)


def _names(plot: _Plot, left: float, slot: float) -> float:
    """Category names under the plot: level, wrapped, or upright. Returns their height."""
    names = plot.data.categories
    wrapped = [plot.wrap(name, slot - 4) for name in names]
    if all(rows is not None for rows in wrapped):
        deep = max(len(rows or []) for rows in wrapped) * (SIZE + 1.5) + 4
        for i, rows in enumerate(wrapped):
            for line, text in enumerate(rows or []):
                plot.text(left + slot * (i + 0.5), deep - (SIZE + 1.5) * (line + 1), text)
        return deep
    short = [plot.cut(name, 90) for name in names]
    deep = max(plot.width(name) for name in short) + 6
    every = math.ceil((SIZE + 1) / slot)
    for i, name in enumerate(short):
        if i % every == 0:
            turned = Group(
                String(
                    0, 0, name, fontName=plot.fonts.regular, fontSize=SIZE, textAnchor="end",
                    fillColor=HexColor(f"#{plot.theme.muted}"),
                )
            )  # fmt: skip
            turned.translate(left + slot * (i + 0.5) + 3, deep - 4)
            turned.rotate(90)
            plot.add(turned)
    return deep


def _upright(plot: _Plot, kind: str) -> None:
    """Columns and lines."""
    wide, names, several = plot.drawing.width, plot.data.categories, len(plot.series) > 1
    share = wide / len(names) * (1 if kind == "line" else 0.76 / len(plot.series))
    labelled = plot.widest + 2 <= share and not (kind == "line" and several)
    left = 0.0 if labelled else max(plot.width(plot.label(t)) for t in plot.ticks) + 8
    slot = (wide - left) / len(names)
    bottom = _names(plot, left, slot)
    if labelled and plot.ends[0] < 0:
        bottom += SIZE + 4
    at = _scale(plot.ends if labelled else plot.ticks, bottom, plot.top)
    if not labelled:
        for tick in plot.ticks:
            plot.line(left, at(tick), wide, at(tick))
            plot.text(left - 5, at(tick) - 3, plot.label(tick), "end")
    thick = slot * 0.76 / len(plot.series)
    for index, column in enumerate(plot.series):
        fill = plot.colour(index)
        run: list[float] = []
        for i, value in enumerate([*column, None]):
            if value is None:  # a gap in the data ends the line
                if len(run) > 2:
                    plot.add(PolyLine(run, strokeColor=fill, strokeWidth=2))
                run = []
                continue
            x, y = left + slot * (i + 0.5), at(value.number)
            below = value.number < 0 and kind != "line"
            if kind == "line":
                run += [x, y]
                plot.add(Circle(x, y, 2.6, fillColor=fill, strokeColor=None))
            else:
                x += thick * (index - (len(plot.series) - 1) / 2)
                low, high = sorted((at(0), y))
                plot.add(
                    Rect(x - thick * 0.47, low, thick * 0.94, high - low,
                         fillColor=fill, strokeColor=None)
                )  # fmt: skip
            if labelled:
                up = -SIZE - 1 if below else (6 if kind == "line" else 3)
                plot.text(x, y + up, plot.label(value.number), strong=True)
    plot.line(left, at(0), wide, at(0))


def draw(
    data: ChartData, kind: str, fmt: Format, theme: Theme, fonts: Fonts, wide: float, most: float
) -> Drawing:
    """A chart wide points across and at most `most` points high."""
    high = HIGH
    if kind == "bar":
        rows = len(data.categories) * max(1.6, len(data.series) * 1.35)
        high = min(max(110.0, rows * (SIZE + 4) + 40), most)
    plot = _Plot(data, fmt, theme, fonts, wide, high)
    if kind == "bar":
        _bars(plot)
    else:
        _upright(plot, kind)
    return plot.drawing
