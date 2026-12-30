"""Charts and tables as plain content: traced values, before any file format draws them."""

from __future__ import annotations

import re
from collections.abc import Callable, Mapping, Sequence
from dataclasses import dataclass, field
from typing import Any

from .data import Table
from .templates import Rendered
from .values import Format, Text, Value, money_code, money_format

KINDS = ("column", "bar", "line")
FORMATS = {
    "num": "#,##0",
    "pct": "0%",
    "usd": "$#,##0",
    "usd_k": '$#,##0.0,"K"',
    "usd_m": '$#,##0.0,,"M"',
    "usd_b": '$#,##0.0,,,"B"',
}
CELL_FORMATS = (*FORMATS, "times", "raw")
_NUMERIC = re.compile(r"[-+(]?[$€£₹¥]?[\d.,]+[)%xKMB]*")


def number_format(fmt: Format) -> str:
    """The Excel number format for a name in FORMATS or for ("€", "M", 1)."""
    return money_code(*money_format(fmt)) if isinstance(fmt, tuple) else FORMATS[fmt]


@dataclass
class ChartData:
    categories: list[str]
    series: dict[str, list[Any]]
    labels: list[str] = field(default_factory=list)  # typed text that needs checking

    @property
    def sources(self) -> set[str]:
        values = [v for column in self.series.values() for v in column]
        return {s for v in values if isinstance(v, Value) for s in v.sources}


def collect(data: Any, x: str | None, y: str | list[str] | None) -> ChartData:
    """Accept a Table with x and y columns, {label: value}, or {series: {label: value}}."""
    if isinstance(data, Table):
        if x is None or y is None:
            raise ValueError(f"Give x= and y= column names from {data.columns}")
        names = [y] if isinstance(y, str) else list(y)
        series = {}
        for name in names:
            column = data.column(name)
            for cell in column:
                if isinstance(cell, Text) and cell.strip():
                    raise ValueError(f"{cell.origin} is {str(cell)!r}, not a number")
            series[name] = [cell if isinstance(cell, Value) else None for cell in column]
        if x not in data.columns:
            raise KeyError(f"{data.name} has no column {x!r}. Columns: {data.columns}")
        categories = data.raw(x)
        return ChartData(categories, series)
    if not isinstance(data, Mapping) or not data:
        raise TypeError("Chart data must be a Table, {label: value} or {series: {label: value}}")
    nested = all(isinstance(item, Mapping) for item in data.values())
    groups = data if nested else {"Value": data}
    categories = list(dict.fromkeys(label for group in groups.values() for label in group))
    series = {str(n): [group.get(c) for c in categories] for n, group in groups.items()}
    typed = [label for label in [*groups, *categories] if not isinstance(label, Text)]
    return ChartData([str(c) for c in categories], series, [str(t) for t in typed])


def numeric_columns(rows: Sequence[Sequence[Rendered]]) -> list[bool]:
    """Which columns hold only numbers, and so are aligned right."""
    return [
        all(_NUMERIC.fullmatch(c.text.strip()) or not c.text.strip() for c in column)
        for column in zip(*rows, strict=True)
    ]


def column_widths(
    rows: Sequence[Sequence[Rendered]],
    total: float,
    pad: float,
    measure: Callable[[str, bool], float],
) -> tuple[list[float], bool]:
    """What each column's text needs, then stretched or squeezed to the total.

    The first row is the header, in bold. Also says whether every whole word fits.
    """
    columns = list(zip(*rows, strict=True))
    want = [max(measure(c.text, i == 0) for i, c in enumerate(col)) + pad for col in columns]
    if sum(want) <= total:
        spare = (total - sum(want)) / len(want)
        return [each + spare for each in want], True
    # Too wide: keep every column at least as wide as its longest word, share the rest
    least = [
        max(measure(w, i == 0) for i, c in enumerate(col) for w in c.text.split() or [""]) + pad
        for col in columns
    ]
    if sum(least) >= total:
        return [each * total / sum(least) for each in least], sum(least) == total
    ratio = (total - sum(least)) / (sum(want) - sum(least))
    return [low + (high - low) * ratio for low, high in zip(least, want, strict=True)], True
