"""The Word document: a report people can go on editing."""

from __future__ import annotations

from collections.abc import Callable, Mapping, Sequence
from typing import Any

from .. import measure, themes
from ..content import ChartData, column_widths, numeric_columns
from ..document import Document, Filler, check_cards
from ..errors import Problem
from ..templates import Rendered
from ..values import Format
from . import scan
from .writing import GAP, TABLE_SIZE, Writer, paragraph

PAGES = {"a4": (595.3, 841.9), "letter": (612.0, 792.0)}
MARGIN = 60.0  # points
PAD = (6.0, 3.5)
TABLE_SIZES = (TABLE_SIZE, 9.0, 8.5, 8.0, 7.5, 7.0)


class Word(Document):
    """A Word document. Add content in order, then call save(). Word breaks the pages.

    The methods take the same arguments as those of Deck. title= may be None, and name=value
    pairs fill {name} placeholders in any text of the call.
    """

    _NAME = "doc"
    _SUFFIX = ".docx"

    def __init__(self, strict: bool | None = None, page: str = "a4") -> None:
        """strict=None blocks typed numbers once any data file has been loaded."""
        super().__init__(strict)
        if page not in PAGES:
            raise ValueError(f"page must be one of {list(PAGES)}, not {page!r}")
        self.theme, self.size = themes.get("ledger"), PAGES[page]
        self._wide = self.size[0] - 2 * MARGIN
        self._texts: list[tuple[str, Rendered]] = []
        self._charts: list[tuple[str, ChartData]] = []
        self._story: list[Callable[[Writer], None]] = []
        self._blocks = 0
        self._title = ""

    # Helpers

    def _start(self, values: dict[str, Any]) -> Filler:
        self._blocks += 1
        return Filler(self, f"block {self._blocks}", values)

    def _line(self, filler: Filler, text: Any, part: str, style: str, keep: bool = False) -> str:
        """Fill a text that has a paragraph of its own."""
        filled = filler.fill(text, part)
        self._texts.append((f"{filler.where}, {part}", filled))
        if part == "title":
            self._title = self._title or filled.text
        self._story.append(lambda writer: writer.add(paragraph(filled.text, style, keep)))
        return filled.text

    def _heading(self, filler: Filler, title: Any) -> str:
        return "" if title is None else self._line(filler, title, "title", "Heading2")

    def _caption(self, filler: Filler, caption: Any) -> None:
        """The line under a block. A table needs some paragraph after it in any case."""
        if caption is None:
            self._story.append(lambda writer: writer.spacer())
        else:
            self._line(filler, caption, "caption", "Caption")

    # Content

    def title(self, title: Any, subtitle: Any = None, **values: Any) -> None:
        """The document's title."""
        filler = self._start(values)
        self._title = self._line(filler, title, "title", "Title", keep=True)
        if subtitle is not None:
            self._line(filler, subtitle, "subtitle", "Subtitle")
        filler.finish()

    def section(self, title: Any, subtitle: Any = None, **values: Any) -> None:
        """A larger heading that starts a new part."""
        filler = self._start(values)
        self._line(filler, title, "title", "Heading1")
        if subtitle is not None:
            self._line(filler, subtitle, "subtitle", "Subtitle", keep=True)
        filler.finish()

    def text(self, text: Any, title: Any = None, **values: Any) -> None:
        """A paragraph."""
        filler = self._start(values)
        self._heading(filler, title)
        self._line(filler, text, "text", "Normal")
        filler.finish()

    def bullets(self, title: Any, items: Sequence[Any], caption: Any = None, **values: Any) -> None:
        """Bullet list. An item may be (text, ["detail", "detail"])."""
        filler = self._start(values)
        self._heading(filler, title)
        filled = filler.items(items)
        self._texts += [(f"{filler.where}, bullets", text) for text, _ in filled]

        def build(writer: Writer) -> None:
            for text, level in filled:
                writer.add(paragraph(text.text, "ListBullet" if level == 1 else "ListBullet2"))

        self._story.append(build)
        self._caption(filler, caption)
        filler.finish()

    def kpi(self, title: Any, cards: Mapping[str, Any], caption: Any = None, **values: Any) -> None:
        """One to four headline figures: {label: value} or {label: (value, "comment")}."""
        check_cards(cards, self._NAME)
        filler = self._start(values)
        self._heading(filler, title)
        filled = [filler.card(label, item) for label, item in cards.items()]
        for card in filled:
            at = f"{filler.where}, card {card[0].text!r}"
            self._texts += [(at, text) for text in card if text]
        room = (self._wide - GAP * (len(filled) - 1)) / len(filled) - 24
        longest = max(measure.width(figure.text, 1, True) for _, figure, _ in filled)
        size = min(24.0, int(2 * room / max(longest, 0.01)) / 2)
        if size < 9:
            fix = "The card is too small. Use fewer cards or shorter text."
            self._note("TEXT_OVERFLOW", f"{filler.where}, kpi", filled[0][1].text[:40], fix)
            size = 9
        texts = [[text.text if text else None for text in card] for card in filled]
        self._story.append(lambda writer: writer.cards(texts, size, caption is not None))
        self._caption(filler, caption)
        filler.finish()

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
        alt = self._heading(filler, title) or ", ".join(data.series)
        self._charts.append((f"{filler.where}, chart", data))
        high = 225.0
        if kind == "bar":
            thick = 14 * len(data.series) + 10
            high = min(max(110.0, thick * len(data.categories) + 40), self.size[1] - 240)
        self._story.append(
            lambda writer: writer.chart(data, kind, fmt, high, alt, caption is not None)
        )
        self._caption(filler, caption)
        filler.finish()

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
        self._heading(filler, title)
        headers, body = filler.table_data(source, columns, fmt)
        rows = [headers, *body]
        at = f"{filler.where}, table"
        self._texts += [(at, cell) for row in rows for cell in row]
        for size in TABLE_SIZES:
            widths, fits = column_widths(
                rows, self._wide, 2 * PAD[0] + 2,
                lambda text, bold, size=size: measure.width(text, size, bold),  # type: ignore[misc]
            )  # fmt: skip
            if fits:
                break
        else:
            fix = "The columns don't fit the page. Choose fewer with columns=, or shorten text."
            self._note("TABLE_OVERFLOW", at, f"{len(headers)} columns", fix)
        texts, right = [[cell.text for cell in row] for row in rows], numeric_columns(body)
        self._story.append(
            lambda writer: writer.table(texts, widths, right, size, PAD, caption is not None)
        )
        self._caption(filler, caption)
        filler.finish()

    def page_break(self) -> None:
        """Continue on a new page."""
        self._story.append(lambda writer: writer.page_break())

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

    def _build(self, found: dict[str, list[dict]]) -> bytes:
        writer = Writer(self.theme, self.size, MARGIN, self._title)
        for build in self._story:
            build(writer)
        content = writer.finish()
        found["texts"] = [{"at": at, "text": text} for at, text in scan.File(content).texts()]
        return content
