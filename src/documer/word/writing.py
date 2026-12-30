"""Writing the .docx: styles, paragraphs, tables and native charts."""

from __future__ import annotations

import io
import re
from collections.abc import Sequence
from typing import Any
from xml.sax.saxutils import escape, quoteattr

import docx
import pptx
from docx.enum.style import WD_STYLE_TYPE
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx.oxml import parse_xml
from docx.oxml.ns import qn
from docx.shared import Emu, Pt

from ..content import ChartData
from ..package import normalise
from ..pptx.charts import add_chart
from ..themes import Theme
from ..values import Format

_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
_C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
_WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
_CHART = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml"
_XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
_CONTROL = re.compile(r"[\x00-\x08\x0c\x0e-\x1f\ufffe\uffff]")  # not allowed in XML

TABLE_SIZE = 9.5
CHART_SIZE = 9
GAP = 10.0  # points between cards


def _twips(points: float) -> int:
    return round(points * 20)


def paragraph(text: str, style: str, keep: bool = False, right: bool = False, size: float = 0):
    """XML of a paragraph. keep holds it on the same page as what follows."""
    text = _CONTROL.sub("", text.replace("\r\n", "\n").replace("\r", "\n").replace("\v", "\n"))
    look = f'<w:sz w:val="{round(size * 2)}"/><w:szCs w:val="{round(size * 2)}"/>' if size else ""
    pieces = [
        "<w:tab/>" if piece == "\t" else "<w:br/>" if piece == "\n"
        else f'<w:t xml:space="preserve">{escape(piece)}</w:t>'
        for piece in re.split(r"([\t\n])", text) if piece
    ]  # fmt: skip
    held, side = "<w:keepNext/>" if keep else "", '<w:jc w:val="right"/>' if right else ""
    return (
        f'<w:p><w:pPr><w:pStyle w:val="{style}"/>{held}{side}</w:pPr>'
        f"<w:r><w:rPr>{look}</w:rPr>{''.join(pieces)}</w:r></w:p>"
    )


def _leave_room(area: Any, top: float) -> None:
    """Keep the right edge of a bar chart free, for the label of the longest bar."""
    for automatic in area.findall(f"{{{_C}}}layout"):
        area.remove(automatic)
    sizes = {"x": 0.02, "y": top, "w": 0.88, "h": 0.96 - top}
    area.insert(
        0,
        parse_xml(
            f'<c:layout xmlns:c="{_C}"><c:manualLayout><c:layoutTarget val="outer"/>'
            '<c:xMode val="edge"/><c:yMode val="edge"/>'
            + "".join(f'<c:{side} val="{size:.2f}"/>' for side, size in sizes.items())
            + "</c:manualLayout></c:layout>"
        ),
    )


class Writer:
    """Builds one document. Everything is added at the end, in order."""

    def __init__(self, theme: Theme, size: tuple[float, float], margin: float, title: str) -> None:
        self.theme, self.wide = theme, size[0] - 2 * margin
        self.docx = docx.Document()
        self._charts = 0
        self._slides: Any = None  # a scratch deck, whose charts are moved here
        self._setup(size, margin, title)

    def _setup(self, size: tuple[float, float], margin: float, title: str) -> None:
        properties = self.docx.core_properties
        properties.title, properties.author, properties.comments = title[:255], "", ""
        page = self.docx.sections[0]
        page.page_width, page.page_height = Pt(size[0]), Pt(size[1])
        page.left_margin = page.right_margin = page.top_margin = page.bottom_margin = Pt(margin)
        # Without this, Word opens the file in compatibility mode
        for setting in self.docx.settings.element.iter(qn("w:compatSetting")):
            if setting.get(qn("w:name")) == "compatibilityMode":
                setting.set(qn("w:val"), "15")
        package = self.docx.part.package
        for key, relation in list(package.rels.items()):
            if relation.reltype.endswith("/thumbnail"):  # a picture of python-docx's template
                del package.rels[key]

        ink, muted, accent = self.theme.ink, self.theme.muted, self.theme.accent
        self._style("Normal", 10.5, ink, after=8)
        self._style("Title", 24, ink, True, after=6)
        self._style("Subtitle", 12, muted, after=16)
        self._style("Heading 1", 17, accent, True, before=22, after=4)
        self._style("Heading 2", 13, ink, True, before=14, after=6)
        self._style("List Bullet", 10.5, ink, after=4)
        self._style("List Bullet 2", 9.5, ink, after=4)
        self._style("Caption", 9, muted, before=5, after=10)
        self._style("Table Text", TABLE_SIZE, ink)
        self._style("Table Heading", TABLE_SIZE, ink, True)
        self._style("Card Label", 9, muted, after=3)
        self._style("Card Figure", 24, accent, True)
        self._style("Card Comment", 8.5, muted, before=3)
        self._style("Spacer", 4, muted, after=4)
        self._style("Footer", 8, muted)
        foot = page.footer.paragraphs[0]
        foot.alignment = 2
        foot._p.append(
            parse_xml(
                f'<w:fldSimple xmlns:w="{_W}" w:instr=" PAGE "><w:r><w:t>1</w:t></w:r>'
                "</w:fldSimple>"
            )
        )

    def _style(
        self,
        name: str,
        size: float,
        colour: str,
        bold: bool = False,
        before: float = 0,
        after: float = 0,
    ) -> None:
        """Set a style's look. Blocks only name styles, so people can restyle the document."""
        styles = self.docx.styles
        if name not in styles:
            made = styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
            made.base_style = styles["Normal"]
        style: Any = styles[name]
        spacing = style.paragraph_format
        spacing.space_before, spacing.space_after = Pt(before), Pt(after)
        spacing.line_spacing = 1.15
        element = style.element
        for tag in ("w:pBdr", "w:contextualSpacing"):
            for unwanted in element.pPr.findall(qn(tag)):
                element.pPr.remove(unwanted)
        if element.rPr is not None:
            element.remove(element.rPr)
        # The cs values are for scripts such as Arabic and Tamil
        weight = "<w:b/><w:bCs/>" if bold else ""
        font, half = self.theme.font, round(size * 2)
        new = parse_xml(
            f'<w:rPr xmlns:w="{_W}"><w:rFonts w:ascii="{font}" w:hAnsi="{font}" w:cs="{font}"/>'
            f'{weight}<w:color w:val="{colour}"/><w:sz w:val="{half}"/><w:szCs w:val="{half}"/>'
            "</w:rPr>"
        )
        element.pPr.addnext(new)

    def add(self, xml: str) -> None:
        tag, rest = re.match(r"<([\w:]+)(.*)", xml, re.S).groups()  # type: ignore[union-attr]
        spaces = f'xmlns:w="{_W}" xmlns:r="{_R}" xmlns:a="{_A}" xmlns:c="{_C}" xmlns:wp="{_WP}"'
        body = self.docx.element.body
        body.sectPr.addprevious(parse_xml(f"<{tag} {spaces}{rest}"))

    def spacer(self) -> None:
        self.add(paragraph("", "Spacer"))

    def page_break(self) -> None:
        self.add(
            '<w:p><w:pPr><w:pStyle w:val="Spacer"/></w:pPr><w:r><w:br w:type="page"/></w:r></w:p>'
        )

    # Tables

    def _table(self, widths: Sequence[float], borders: str, pad: tuple[float, float], rows: str):
        sides = (("top", pad[1]), ("left", pad[0]), ("bottom", pad[1]), ("right", pad[0]))
        margins = "".join(f'<w:{s} w:w="{_twips(size)}" w:type="dxa"/>' for s, size in sides)
        grid = "".join(f'<w:gridCol w:w="{_twips(wide)}"/>' for wide in widths)
        self.add(
            f'<w:tbl><w:tblPr><w:tblW w:w="{sum(map(_twips, widths))}" w:type="dxa"/>'
            f'<w:tblBorders>{borders}</w:tblBorders><w:tblLayout w:type="fixed"/>'
            f'<w:tblCellMar>{margins}</w:tblCellMar><w:tblLook w:val="0020" w:firstRow="1"/>'
            f"</w:tblPr><w:tblGrid>{grid}</w:tblGrid>{rows}</w:tbl>"
        )

    def _cell(self, wide: float, content: str, shaded: bool, align: str) -> str:
        fill = f'<w:shd w:val="clear" w:color="auto" w:fill="{self.theme.surface}"/>'
        return (
            f'<w:tc><w:tcPr><w:tcW w:w="{_twips(wide)}" w:type="dxa"/>{fill if shaded else ""}'
            f'<w:vAlign w:val="{align}"/></w:tcPr>{content}</w:tc>'
        )

    def table(
        self,
        rows: Sequence[Sequence[str]],
        widths: Sequence[float],
        right: Sequence[bool],
        size: float,
        pad: tuple[float, float],
        captioned: bool,
    ) -> None:
        """A table whose first row is its header, repeated on every page."""
        rule = f'w:val="single" w:sz="4" w:space="0" w:color="{self.theme.rule}"'
        own = 0 if size == TABLE_SIZE else size
        lines = []
        for number, row in enumerate(rows):
            head = number == 0
            keep = head or (captioned and number == len(rows) - 1)
            style = "TableHeading" if head else "TableText"
            cells = "".join(
                self._cell(wide, paragraph(text, style, keep, side, own), head, "center")
                for text, wide, side in zip(row, widths, right, strict=True)
            )
            mark = "<w:tblHeader/>" if head else ""
            lines.append(f"<w:tr><w:trPr><w:cantSplit/>{mark}</w:trPr>{cells}</w:tr>")
        borders = f"<w:bottom {rule}/><w:insideH {rule}/>"
        self._table(widths, borders, pad, "".join(lines))

    def cards(self, cards: Sequence[Sequence[str | None]], size: float, captioned: bool) -> None:
        """Shaded cells in a row, with narrow empty cells between them."""
        wide = (self.wide - GAP * (len(cards) - 1)) / len(cards)
        styles = (("CardLabel", 0.0), ("CardFigure", size), ("CardComment", 0.0))
        cells = []
        for card in cards:
            lines = [
                paragraph(text, style, captioned, size=own)
                for text, (style, own) in zip(card, styles, strict=True)
                if text is not None
            ]
            cells.append(self._cell(wide, "".join(lines), True, "top"))
        # Without its own margins of zero, Word would widen the gap and squeeze the cards
        none = "".join(f'<w:{side} w:w="0" w:type="dxa"/>' for side in ("left", "right"))
        between = self._cell(GAP, paragraph("", "Spacer", captioned), False, "top").replace(
            "<w:vAlign", f"<w:tcMar>{none}</w:tcMar><w:vAlign"
        )
        widths = ([wide, GAP] * len(cards))[:-1]
        row = f"<w:tr><w:trPr><w:cantSplit/></w:trPr>{between.join(cells)}</w:tr>"
        self._table(widths, "", (10, 8), row)

    # Charts

    def chart(
        self, data: ChartData, kind: str, fmt: Format, high: float, alt: str, captioned: bool
    ) -> None:
        """A native chart with its own workbook, the same as on a slide."""
        if self._slides is None:
            self._slides = pptx.Presentation()
        slide = self._slides.slides.add_slide(self._slides.slide_layouts[6])
        box = (0, 0, self.wide / 72, high / 72)
        frame = add_chart(slide, data, kind, fmt, self.theme, box, alt, CHART_SIZE)
        source = frame.chart.part
        space = source._element
        # Word draws a white box with a border around charts that don't say otherwise
        clear = parse_xml(
            f'<c:spPr xmlns:c="{_C}" xmlns:a="{_A}"><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>'
        )
        space.find(f"{{{_C}}}txPr").addprevious(clear)
        if space.find(f"{{{_C}}}roundedCorners") is None:
            corners = parse_xml(f'<c:roundedCorners xmlns:c="{_C}" val="0"/>')
            date = space.find(f"{{{_C}}}date1904")
            if date is None:
                space.insert(0, corners)
            else:
                date.addnext(corners)

        if kind == "bar" and frame.chart.plots[0].has_data_labels:
            top = 0.14 if len(data.series) > 1 else 0.04  # below the legend
            _leave_room(space.find(f".//{{{_C}}}plotArea"), top)

        self._charts += 1
        number, package = self._charts, self.docx.part.package
        book = Part(
            PackURI(f"/word/embeddings/chart{number}.xlsx"), _XLSX,
            source.chart_workbook.xlsx_part.blob, package,
        )  # fmt: skip
        part = Part(PackURI(f"/word/charts/chart{number}.xml"), _CHART, None, package)
        link = part.relate_to(book, f"{_R}/package")
        space.find(f"{{{_C}}}externalData").set(f"{{{_R}}}id", link)
        part._blob = source.blob
        shown = self.docx.part.relate_to(part, f"{_R}/chart")
        wide_emu, high_emu = Emu(Pt(self.wide)), Emu(Pt(high))
        self.add(
            f'<w:p><w:pPr><w:pStyle w:val="Spacer"/>{"<w:keepNext/>" if captioned else ""}</w:pPr>'
            f'<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">'
            f'<wp:extent cx="{wide_emu}" cy="{high_emu}"/>'
            f'<wp:docPr id="{number}" name="Chart {number}" descr={quoteattr(alt)}/>'
            f'<wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="{_C}">'
            f'<c:chart r:id="{shown}"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>'
            "</w:p>"
        )

    def finish(self) -> bytes:
        buffer = io.BytesIO()
        self.docx.save(buffer)
        return normalise(buffer.getvalue())
