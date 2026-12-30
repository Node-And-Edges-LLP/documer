"""Reading every cell, chart and image back out of a workbook."""

from __future__ import annotations

from collections.abc import Iterator
from typing import Any


def cells(book: Any) -> Iterator[tuple[str, Any]]:
    """Every filled cell, with its place such as Summary!B4."""
    for sheet in book.worksheets:
        for row in sheet.iter_rows():
            for cell in row:
                if cell.value is not None:
                    yield f"{sheet.title}!{cell.coordinate}", cell


def is_number(cell: Any) -> bool:
    return isinstance(cell.value, (int, float)) and not isinstance(cell.value, bool)


def _plain(ref: Any) -> str:
    """A reference such as 'Chart data'!$B$2:$B$5 without quotes and dollar signs."""
    return str(ref or "").replace("$", "").replace("'", "")


def chart_refs(chart: Any) -> list[str]:
    """Which cells a chart draws."""
    refs = []
    for series in chart.ser:
        numbers = series.val.numRef if series.val else None
        names = (series.cat.strRef or series.cat.numRef) if series.cat else None
        refs.append(f"{_plain(names.f if names else '')} {_plain(numbers.f if numbers else '')}")
    return refs
