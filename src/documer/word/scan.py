"""Reading the text and charts back out of a .docx, also after Word has saved it."""

from __future__ import annotations

import io
import posixpath
import re
import zipfile
from collections.abc import Iterator
from typing import Any

from lxml import etree
from pptx.chart.chart import Chart
from pptx.oxml import parse_xml

_W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
_R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
_A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
_C = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
_M = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"
_FALLBACK = "{http://schemas.openxmlformats.org/markup-compatibility/2006}Fallback"
_IMAGES = {
    f"{_A}blip",
    "{urn:schemas-microsoft-com:vml}imagedata",
    "{urn:schemas-microsoft-com:office:office}OLEObject",
    "{http://schemas.openxmlformats.org/drawingml/2006/diagram}relIds",
    "{http://schemas.microsoft.com/office/drawing/2014/chartex}chart",
}
# Deleted text that is still in the file, and second copies of text boxes
_SKIP = {f"{_W}del", f"{_W}moveFrom", _FALLBACK}
_PAGE_FIELDS = {"PAGE", "NUMPAGES", "SECTIONPAGES", "PAGEREF"}  # Word fills these in
_PLAIN = {f"{_W}tab": " ", f"{_W}br": " ", f"{_W}cr": " ", f"{_W}noBreakHyphen": "-"}


def _nodes(node: Any, stop: str = "") -> Iterator[Any]:
    """Everything below a node, without what is not shown or lies in a `stop` element."""
    for child in node:
        if isinstance(child.tag, str) and child.tag not in _SKIP and child.tag != stop:
            yield child
            yield from _nodes(child, stop)


def _is_page_field(instruction: str) -> bool:
    return instruction.split()[:1] != [] and instruction.split()[0].upper() in _PAGE_FIELDS


def _text(paragraph: Any) -> str:
    """A paragraph's own text, without page numbers and text boxes."""
    hidden = {
        id(node)
        for field in paragraph.iter(f"{_W}fldSimple")
        if _is_page_field(field.get(f"{_W}instr", ""))
        for node in field.iter()
    }
    out: list[str] = []
    fields: list[list[Any]] = []  # open fields: instruction, and whether its result has begun
    for node in _nodes(paragraph, f"{_W}p"):
        if node.tag == f"{_W}fldChar":
            step = node.get(f"{_W}fldCharType")
            if step == "begin":
                fields.append(["", False])
            elif step == "separate" and fields:
                fields[-1][1] = True
            elif step == "end" and fields:
                fields.pop()
        elif node.tag == f"{_W}instrText" and fields:
            fields[-1][0] += node.text or ""
        elif id(node) in hidden or any(done and _is_page_field(what) for what, done in fields):
            continue
        elif node.tag in (f"{_W}t", f"{_M}t"):
            out.append(node.text or "")
        elif node.tag in _PLAIN and node.getparent().tag == f"{_W}r":
            out.append(_PLAIN[node.tag])
    return " ".join("".join(out).split())


def _outer(node: Any, tag: str) -> Iterator[Any]:
    """The nearest elements with a tag, not those nested in one another."""
    for child in node:
        if child.tag == tag:
            yield child
        elif isinstance(child.tag, str) and child.tag not in _SKIP:
            yield from _outer(child, tag)


class File:
    """A .docx, read without python-docx, which overlooks text boxes and tracked changes."""

    def __init__(self, content: bytes) -> None:
        with zipfile.ZipFile(io.BytesIO(content)) as archive:
            self._parts = {name: archive.read(name) for name in archive.namelist()}
        self._main = etree.fromstring(self._parts["word/document.xml"])
        if self._main.tag != f"{_W}document":
            raise ValueError('It is in the "Strict Open XML" format. Save it as a normal .docx')
        self._counts = {"paragraph": 0, "table": 0}

    def _next(self, what: str) -> str:
        self._counts[what] += 1
        return f"{what} {self._counts[what]}"

    def _walk(self, node: Any, place: str = "") -> Iterator[tuple[str, str]]:
        for child in node:
            if not isinstance(child.tag, str) or child.tag in _SKIP:
                continue
            if child.tag == f"{_W}tbl":
                table = self._next("table")
                for r, row in enumerate(_outer(child, f"{_W}tr"), 1):
                    for c, cell in enumerate(_outer(row, f"{_W}tc"), 1):
                        # Empty cells count too, so that a cleared figure is seen
                        text = " ".join(text for _, text in self._walk(cell, "cell"))
                        yield place or f"{table}, row {r}, column {c}", text
                continue
            if child.tag == f"{_W}p" and (text := _text(child)):
                yield place or self._next("paragraph"), text
            yield from self._walk(child, place)

    def texts(self) -> Iterator[tuple[str, str]]:
        """Every paragraph and table cell, with its place."""
        self._counts = {"paragraph": 0, "table": 0}
        yield from self._walk(self._main)
        for name in sorted(self._parts):
            kind = re.sub(r"^word/|\d*\.xml$", "", name)
            if kind in ("header", "footer", "footnotes", "endnotes"):
                yield from self._walk(etree.fromstring(self._parts[name]), kind)
        for number, space in enumerate(self._spaces(), 1):
            for node in space.iter(f"{_A}t"):
                if node.text and node.text.strip():  # a title typed on a chart
                    yield f"chart {number}, text", " ".join(node.text.split())

    def _spaces(self) -> Iterator[Any]:
        """The XML of each chart, in the order they appear."""
        links = self._parts.get("word/_rels/document.xml.rels")
        targets = {}
        if links:
            targets = {
                link.get("Id"): posixpath.normpath(posixpath.join("/word", link.get("Target")))
                for link in etree.fromstring(links)
                if link.get("TargetMode") != "External"
            }
        for node in _nodes(self._main):
            if node.tag == f"{_C}chart":
                yield parse_xml(self._parts[targets[node.get(f"{_R}id")].lstrip("/")])

    def charts(self) -> list[Any]:
        return [Chart(space, None) for space in self._spaces()]

    def images(self) -> int:
        """Pictures, diagrams and embedded objects, whose numbers can't be read."""
        parts = [
            self._main,
            *(
                etree.fromstring(content)
                for name, content in self._parts.items()
                if name.startswith(("word/header", "word/footer")) and name.endswith(".xml")
            ),
        ]
        return sum(node.tag in _IMAGES for part in parts for node in _nodes(part))
