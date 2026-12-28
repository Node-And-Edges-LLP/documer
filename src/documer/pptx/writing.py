"""Putting styled text into shapes and table cells."""

from __future__ import annotations

from collections.abc import Sequence
from dataclasses import dataclass
from typing import Any

from lxml import etree
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Emu, Pt

from ..templates import Rendered

_A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"


@dataclass
class Style:
    size: int
    bold: bool = False
    colour: str = "000000"
    before: float = 0  # points above the paragraph
    bullet: bool = False
    indent: float = 0  # points
    align: Any = PP_ALIGN.LEFT  # None keeps the shape's own alignment


def _bullet(paragraph: Any, indent: float) -> None:
    properties = paragraph._p.get_or_add_pPr()
    properties.set("marL", str(Pt(indent)))
    properties.set("indent", str(-Pt(16)))
    # The schema wants bullets after spacing, so append only once spacing is set
    etree.SubElement(properties, f"{_A}buFont").set("typeface", "Arial")
    etree.SubElement(properties, f"{_A}buChar").set("char", "•")


def write(target: Any, parts: Sequence[tuple[Rendered, Style]], font: str) -> Rendered:
    """Replace the text of a shape or cell. Returns all of it, with spans adjusted."""
    whole = Rendered("")
    frame = target.text_frame
    frame.clear()
    first = True
    for rendered, style in parts:
        if not first:
            whole.text += "\n"
        offset = len(whole.text)
        whole.spans += [(a + offset, b + offset, shown) for a, b, shown in rendered.spans]
        whole.text += rendered.text
        for index, line in enumerate(rendered.text.split("\n")):
            paragraph = frame.paragraphs[0] if first else frame.add_paragraph()
            if style.align is not None:
                paragraph.alignment = style.align
            if not first:
                paragraph.space_before = Pt(style.before if index == 0 else 0)
            first = False
            if style.bullet:
                _bullet(paragraph, style.indent)
            run = paragraph.add_run()
            run.text = line
            run.font.name, run.font.size, run.font.bold = font, Pt(style.size), style.bold
            run.font.color.rgb = RGBColor.from_string(style.colour)
            run._r.get_or_add_rPr().set("kern", "0")  # widths.json has no kerning
    return whole


def bottom_line(cell: Any, colour: str, points: float) -> None:
    """A rule under a table cell. python-pptx has no API for cell borders."""
    properties = cell._tc.get_or_add_tcPr()
    for index, side in enumerate(("lnL", "lnR", "lnT", "lnB")):  # must precede the fill
        line = etree.Element(f"{_A}{side}")
        if side == "lnB":
            line.set("w", str(Emu(Pt(points))))
            fill = etree.SubElement(line, f"{_A}solidFill")
            etree.SubElement(fill, f"{_A}srgbClr").set("val", colour)
        else:
            line.set("w", "0")
            etree.SubElement(line, f"{_A}noFill")
        properties.insert(index, line)
