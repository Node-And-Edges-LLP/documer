"""The Pdf: a report that flows over as many pages as it needs."""

from __future__ import annotations

import io
from collections.abc import Callable, Mapping, Sequence
from pathlib import Path
from typing import Any
from xml.sax.saxutils import escape

from reportlab.lib.colors import HexColor
from reportlab.lib.pagesizes import A4, LETTER
from reportlab.lib.styles import ParagraphStyle
from reportlab.platypus import (
    BaseDocTemplate,
    CondPageBreak,
    Flowable,
    Frame,
    KeepTogether,
    PageBreak,
    PageTemplate,
    Paragraph,
    Spacer,
    Table,
    TableStyle,
)
from reportlab.platypus.doctemplate import LayoutError

from .. import themes
from ..content import ChartData, column_widths, numeric_columns
from ..document import Document, Filler, check_cards
from ..errors import DocumerError, Problem
from ..templates import Rendered
from ..values import Format
from . import charts
from .fonts import Fonts
from .verify import page_texts

PAGES = {"a4": A4, "letter": LETTER}
MARGIN = 60.0  # points
PAD_X, PAD_Y, GAP = 6.0, 4.0, 10.0
TABLE_SIZES = (9.5, 9.0, 8.5, 8.0, 7.5, 7.0)
Font = str | Path | tuple[str | Path, str | Path]


class Pdf(Document):
    """A PDF report. Add content in order, then call save(). Pages break by themselves.

    The methods take the same arguments as those of Deck. title= may be None, and name=value
    pairs fill {name} placeholders in any text of the call.
    """

    _NAME = "pdf"
    _SUFFIX = ".pdf"

    def __init__(
        self,
        theme: str = "ledger",
        strict: bool | None = None,
        page: str = "a4",
        font: Font | None = None,
    ) -> None:
        """font is a .ttf file, or (regular, bold), for characters Helvetica doesn't have."""
        super().__init__(strict)
        if page not in PAGES:
            raise ValueError(f"page must be one of {list(PAGES)}, not {page!r}")
        self.theme, self.size, self.fonts = themes.get(theme), PAGES[page], Fonts.load(font)
        self._wide = self.size[0] - 2 * MARGIN
        self._high = self.size[1] - 2 * MARGIN
        self._texts: list[tuple[str, Rendered]] = []
        self._charts: list[tuple[str, ChartData]] = []
        # Functions, because reportlab uses its objects up while laying out pages
        self._story: list[Callable[[], list[Flowable]]] = []
        self._blocks = 0
        self._title = ""

    # Helpers

    def _start(self, values: dict[str, Any]) -> Filler:
        self._blocks += 1
        return Filler(self, f"block {self._blocks}", values)

    def _keep(self, where: str, *texts: Rendered) -> None:
        """Remember text that goes on the page, to check and to list in the proof."""
        for text in texts:
            self._texts.append((where, text))
            self._drawable(where, text.text)

    def _drawable(self, where: str, text: str) -> None:
        if missing := self.fonts.missing(text):
            fix = (
                'Use other characters, or a font that has them: Pdf(font="arial.ttf"). '
                "Scripts with joined letters, such as Arabic or Hindi, can't be drawn."
            )
            self._note("UNSUPPORTED_CHARACTER", where, missing[:40], fix)

    def _style(
        self,
        size: float,
        colour: str | None = None,
        bold: bool = False,
        before: float = 0,
        after: float = 0,
        **more: Any,
    ) -> ParagraphStyle:
        return ParagraphStyle(
            "text",
            fontName=self.fonts.bold if bold else self.fonts.regular,
            fontSize=size,
            leading=size * 1.35,
            textColor=HexColor(f"#{colour or self.theme.ink}"),
            spaceBefore=before,
            spaceAfter=after,
            **more,
        )

    @staticmethod
    def _paragraph(text: Rendered, style: ParagraphStyle, bullet: str | None = None) -> Paragraph:
        return Paragraph(escape(text.text).replace("\n", "<br/>"), style, bulletText=bullet)

    def _heading(self, filler: Filler, title: Any) -> Callable[[], list[Flowable]]:
        if title is None:
            return lambda: [Spacer(1, 6)]
        text = filler.fill(title, "title")
        self._keep(f"{filler.where}, title", text)
        self._title = self._title or text.text
        style = self._style(13, bold=True, before=14, after=6, keepWithNext=1)
        return lambda: [self._paragraph(text, style)]

    def _caption(self, filler: Filler, caption: Any) -> Callable[[], list[Flowable]]:
        if caption is None:
            return lambda: [Spacer(1, 8)]
        text = filler.fill(caption, "caption")
        self._keep(f"{filler.where}, caption", text)
        style = self._style(9, self.theme.muted, before=5, after=10)
        return lambda: [self._paragraph(text, style)]

    # Content

    def title(self, title: Any, subtitle: Any = None, **values: Any) -> None:
        """The report's title, at the top of a page."""
        filler = self._start(values)
        text = filler.fill(title, "title")
        self._keep(f"{filler.where}, title", text)
        self._title = text.text
        large = self._style(24, bold=True, after=6)
        small = self._style(12, self.theme.muted, after=16)
        below = None if subtitle is None else filler.fill(subtitle, "subtitle")
        if below:
            self._keep(f"{filler.where}, subtitle", below)
        filler.finish()
        self._story.append(
            lambda: [
                self._paragraph(text, large),
                self._paragraph(below, small) if below else Spacer(1, 10),
            ]
        )

    def section(self, title: Any, subtitle: Any = None, **values: Any) -> None:
        """A larger heading that starts a new part."""
        filler = self._start(values)
        text = filler.fill(title, "title")
        self._keep(f"{filler.where}, title", text)
        below = None if subtitle is None else filler.fill(subtitle, "subtitle")
        if below:
            self._keep(f"{filler.where}, subtitle", below)
        filler.finish()
        self._title = self._title or text.text
        large = self._style(17, self.theme.accent, True, before=22, after=4, keepWithNext=1)
        small = self._style(10.5, self.theme.muted, after=4, keepWithNext=1)
        self._story.append(
            lambda: [
                CondPageBreak(110),
                self._paragraph(text, large),
                *([self._paragraph(below, small)] if below else []),
            ]
        )

    def text(self, text: Any, title: Any = None, **values: Any) -> None:
        """A paragraph."""
        filler = self._start(values)
        heading = self._heading(filler, title) if title is not None else list
        body = filler.fill(text, "text")
        self._keep(f"{filler.where}, text", body)
        filler.finish()
        style = self._style(10.5, after=8)
        self._story.append(lambda: [*heading(), self._paragraph(body, style)])

    def bullets(self, title: Any, items: Sequence[Any], caption: Any = None, **values: Any) -> None:
        """Bullet list. An item may be (text, ["detail", "detail"])."""
        filler = self._start(values)
        heading, filled = self._heading(filler, title), filler.items(items)
        self._keep(f"{filler.where}, bullets", *(text for text, _ in filled))
        below = self._caption(filler, caption)
        filler.finish()
        styles = {
            level: self._style(
                size, after=4, leftIndent=14 * level, bulletIndent=14 * level - 11,
                bulletColor=HexColor(f"#{self.theme.accent}"),
            )
            for level, size in ((1, 10.5), (2, 9.5))
        }  # fmt: skip
        self._story.append(
            lambda: [
                *heading(),
                *(self._paragraph(text, styles[level], "•") for text, level in filled),
                *below(),
            ]
        )

    def kpi(self, title: Any, cards: Mapping[str, Any], caption: Any = None, **values: Any) -> None:
        """One to four headline figures: {label: value} or {label: (value, "comment")}."""
        check_cards(cards, self._NAME)
        filler = self._start(values)
        heading = self._heading(filler, title)
        filled = [filler.card(label, item) for label, item in cards.items()]
        for card in filled:
            self._keep(f"{filler.where}, card {card[0].text!r}", *(text for text in card if text))
        below = self._caption(filler, caption)
        filler.finish()
        wide = (self._wide - GAP * (len(filled) - 1)) / len(filled)
        longest = max(self.fonts.width(figure.text, 1, True) for _, figure, _ in filled)
        size = min(24.0, (wide - 24) / max(longest, 0.01))
        if size < 9:
            fix = "The card is too small. Use fewer cards or shorter text."
            self._note("TEXT_OVERFLOW", f"{filler.where}, kpi", filled[0][1].text[:40], fix)
            size = 9
        muted = self.theme.muted
        styles = (
            self._style(9, muted, after=3),
            self._style(size, self.theme.accent, True),
            self._style(8.5, muted, before=3),
        )
        look = [("VALIGN", (0, 0), (-1, -1), "TOP")]
        surface = HexColor(f"#{self.theme.surface}")
        for column in range(0, 2 * len(filled), 2):
            look.append(("BACKGROUND", (column, 0), (column, 0), surface))  # type: ignore[arg-type]
        for side in ("LEFTPADDING", "RIGHTPADDING", "TOPPADDING", "BOTTOMPADDING"):
            look.append((side, (0, 0), (-1, -1), 10))  # type: ignore[arg-type]

        def build() -> list[Flowable]:
            row: list[Any] = []
            for card in filled:
                pairs = zip(card, styles, strict=True)
                row += [[self._paragraph(text, style) for text, style in pairs if text], ""]
            widths = ([wide, GAP] * len(filled))[:-1]
            return [KeepTogether([*heading(), Table([row[:-1]], widths, style=look), *below()])]

        self._story.append(build)

    def chart(
        self,
        title: Any,
        source: Any,
        x: str | None = None,
        y: str | list[str] | None = None,
        kind: str = "column",
        fmt: Format = "num",
        caption: Any = None,
        **values: Any,
    ) -> None:
        """A chart. source is a Table with x= and y=, or {label: value}."""
        filler = self._start(values)
        data = filler.chart_data(source, x, y, kind, fmt)
        heading = self._heading(filler, title)
        at = f"{filler.where}, chart"
        self._charts.append((at, data))
        names = " ".join([*data.categories, *data.series])
        symbol = fmt[0] if isinstance(fmt, tuple) and fmt else ""
        self._drawable(at, f"{names} {symbol}")
        below = self._caption(filler, caption)
        filler.finish()
        most = self._high - 90
        self._story.append(
            lambda: [
                KeepTogether(
                    [
                        *heading(),
                        charts.draw(data, kind, fmt, self.theme, self.fonts, self._wide, most),
                        *below(),
                    ]
                )
            ]
        )

    def table(
        self,
        title: Any,
        source: Any,
        columns: Any = None,
        fmt: Mapping[str, Format] | None = None,
        caption: Any = None,
        **values: Any,
    ) -> None:
        """A table of any length. Its header is repeated on every page.

        columns picks columns, or renames them: {"revenue": "Revenue"}.
        fmt sets formats: {"revenue": "usd_m"}. Others appear as written in the file.
        """
        filler = self._start(values)
        heading = self._heading(filler, title)
        headers, body = filler.table_data(source, columns, fmt)
        rows = [headers, *body]
        at = f"{filler.where}, table"
        self._keep(at, *(cell for row in rows for cell in row))
        below = self._caption(filler, caption)
        filler.finish()
        for size in TABLE_SIZES:
            widths, fits = column_widths(
                rows, self._wide, 2 * PAD_X + 1,
                lambda text, bold, size=size: self.fonts.width(text, size, bold),  # type: ignore[misc]
            )  # fmt: skip
            if fits:
                break
        else:
            fix = "The columns don't fit the page. Choose fewer with columns=, or shorten text."
            self._note("TABLE_OVERFLOW", at, f"{len(headers)} columns", fix)
        theme = self.theme
        styles = [
            [self._style(size, bold=bold, alignment=2 if right else 0) for bold in (True, False)]
            for right in numeric_columns(body)
        ]
        rule = HexColor(f"#{theme.rule}")
        look = TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), HexColor(f"#{theme.surface}")),
                ("LINEBELOW", (0, 0), (-1, -1), 0.5, rule),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("LEFTPADDING", (0, 0), (-1, -1), PAD_X),
                ("RIGHTPADDING", (0, 0), (-1, -1), PAD_X),
                ("TOPPADDING", (0, 0), (-1, -1), PAD_Y),
                ("BOTTOMPADDING", (0, 0), (-1, -1), PAD_Y),
            ]
        )

        def build() -> list[Flowable]:
            cells = [
                [self._paragraph(c, styles[i][min(r, 1)]) for i, c in enumerate(row)]
                for r, row in enumerate(rows)
            ]
            # Without keepWithNext: that would push a long table to a page of its own
            top = [CondPageBreak(110), *heading()]
            for item in top:
                item.keepWithNext = 0
            return [*top, Table(cells, widths, repeatRows=1, style=look), *below()]

        self._story.append(build)

    def page_break(self) -> None:
        """Continue on a new page."""
        self._story.append(lambda: [PageBreak()])

    # Checking and saving

    def _empty(self) -> bool:
        return not self._story

    def _review(self) -> tuple[list[Problem], dict[str, list[dict]]]:
        problems = list(self._problems)
        found: dict[str, list[dict]] = {"figures": [], "charts": []}
        for where, text in self._texts:
            problems += self._numbers(text.text, [(a, b) for a, b, _ in text.spans], where)
            found["figures"] += [self._figure({"at": where}, shown) for *_, shown in text.spans]
        found["charts"] = [self._plotted({"at": where}, data) for where, data in self._charts]
        return list(dict.fromkeys(problems)), found

    def _page(self, canvas: Any, _: Any) -> None:
        theme, (wide, high) = self.theme, self.size
        canvas.saveState()
        if theme.paper != "FFFFFF":
            canvas.setFillColor(HexColor(f"#{theme.paper}"))
            canvas.rect(0, 0, wide, high, stroke=0, fill=1)
        canvas.setFont(self.fonts.regular, 8)
        canvas.setFillColor(HexColor(f"#{theme.muted}"))
        canvas.drawRightString(wide - MARGIN, MARGIN / 2, str(canvas.getPageNumber()))
        canvas.restoreState()

    def _build(self, found: dict[str, list[dict]]) -> bytes:
        buffer = io.BytesIO()
        pages = BaseDocTemplate(
            buffer, pagesize=self.size, title=self._title, author="", creator="Documer",
            invariant=1,  # no dates or random ids, so the same input gives the same file
        )  # fmt: skip
        frame = Frame(
            MARGIN, MARGIN, self._wide, self._high,
            leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0,
        )  # fmt: skip
        pages.addPageTemplates(PageTemplate(frames=[frame], onPage=self._page))
        try:
            pages.build([item for make in self._story for item in make()])
        except LayoutError:
            fix = "A table row or card is taller than a page. Shorten its text."
            raise DocumerError([Problem("TEXT_OVERFLOW", "pdf", "one block", fix)]) from None
        content = buffer.getvalue()
        found["pages"] = [
            {"page": number, "text": text} for number, text in enumerate(page_texts(content), 1)
        ]
        return content
