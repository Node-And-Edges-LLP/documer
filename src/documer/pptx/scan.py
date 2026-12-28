"""Reading every piece of text back out of a deck, however it was put there."""

from __future__ import annotations

from collections.abc import Iterator
from dataclasses import dataclass
from typing import Any

from pptx.enum.shapes import MSO_SHAPE_TYPE


@dataclass(frozen=True)
class Found:
    slide: int
    page: int  # stays the same when slides are reordered; negative for notes
    shape_id: int
    where: str
    kind: str  # "text", "chart" or "image"
    text: str = ""
    cell: str = ""
    chart: Any = None

    @property
    def key(self) -> tuple[int, int, str]:
        return (self.page, self.shape_id, self.cell)


def _shapes(shapes: Any) -> Iterator[Any]:
    for shape in shapes:
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from _shapes(shape.shapes)
        else:
            yield shape


def scan(presentation: Any) -> Iterator[Found]:
    for number, slide in enumerate(presentation.slides, 1):
        pages = [(slide, slide.slide_id, f"slide {number}")]
        if slide.has_notes_slide:
            pages.append((slide.notes_slide, -slide.slide_id, f"slide {number} notes"))
        for page, page_id, label in pages:
            for shape in _shapes(page.shapes):
                at = (number, page_id, shape.shape_id, f"{label}, {shape.name}")
                if shape.has_text_frame:
                    yield Found(*at, "text", shape.text_frame.text)
                elif getattr(shape, "has_table", False):
                    for r, row in enumerate(shape.table.rows):
                        for c, cell in enumerate(row.cells):
                            yield Found(*at, "text", cell.text_frame.text, f"{r},{c}")
                elif getattr(shape, "has_chart", False):
                    yield Found(*at, "chart", chart=shape.chart)
                elif shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                    yield Found(*at, "image")
