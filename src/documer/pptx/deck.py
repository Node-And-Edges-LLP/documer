"""The Deck: ready-made slides, build-your-own slides, custom slides, and saving."""

from __future__ import annotations

import io
import json
import re
from collections.abc import Mapping, Sequence
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any

import pptx
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE
from pptx.util import Emu, Inches

from .. import check, data, measure, themes
from ..data import Table
from ..errors import DocumerError, Problem
from ..templates import Rendered, render
from ..values import Format, Shown, Value, money_format
from . import charts
from .blocks import Block, Box, ChartBlock, KpiBlock, Stack, TableBlock, TextBlock, draw_row, split
from .package import content_hash, normalise
from .scan import scan
from .writing import Style, write

MARGIN, WIDE, HIGH = 0.6, 13.333, 7.5  # inches
CONTENT = WIDE - 2 * MARGIN
TOP, BOTTOM, CAPTIONED = 1.75, 6.95, 6.1
CELL_FORMATS = (*charts.FORMATS, "times", "raw")


@dataclass(frozen=True)
class Saved:
    """What save() wrote. Printing it is enough to confirm success."""

    path: Path
    proof: Path
    figures: int
    warnings: list[Problem] = field(default_factory=list)

    def __str__(self) -> str:
        lines = [f"Saved {self.path} ({self.figures} figures traced, proof in {self.proof.name})"]
        return "\n".join([*lines, *(f"  {warning}" for warning in self.warnings)])


class _Maker:
    """Turns arguments into blocks. Shared by ready-made and build-your-own slides."""

    def __init__(self, deck: Deck, where: str, values: dict[str, Any]) -> None:
        self.deck, self.where, self.values = deck, where, values
        self.used: set[str] = set()

    def fill(self, template: Any, part: str) -> Rendered:
        where = f"{self.where}, {part}"
        return render(template, self.values, where, self.deck._problems, self.used)

    def finish(self) -> None:
        for name in sorted(self.values.keys() - self.used):
            fix = f"Add {{{name}}} to the text, or remove the argument."
            if name in ("size", "bold", "color", "font", "align", "font_size"):
                fix = f"There is no {name}= here, remove it. Documer picks sizes and colours."
            self.deck._note("UNUSED_VALUE", self.where, name, fix)

    @staticmethod
    def _known(fmt: Format, names: Any, what: str) -> None:
        if isinstance(fmt, tuple):
            money_format(fmt)  # raises if it is wrong
        elif fmt not in names:
            raise ValueError(f'{what} must be one of {list(names)} or ("€", "M"), not {fmt!r}')

    def text(self, template: Any) -> TextBlock:
        return TextBlock(f"{self.where}, text", [(self.fill(template, "text"), 0)])

    def bullets(self, items: Any, heading: Any = None) -> TextBlock:
        if isinstance(items, str) or not isinstance(items, Sequence):
            raise TypeError('bullets need a list: ["first", ("second", ["detail"])]')
        filled = []
        for item in items:
            main, details = item if isinstance(item, tuple) else (item, [])
            if isinstance(details, str):
                details = [details]
            filled.append((self.fill(main, "bullets"), 1))
            filled += [(self.fill(detail, "bullets"), 2) for detail in details]
        title = None if heading is None else self.fill(heading, "heading")
        return TextBlock(f"{self.where}, bullets", filled, title, (22, 14))

    def kpi(self, label: Any, item: Any) -> KpiBlock:
        part = f"card {str(label)!r}"
        figure, comment = item if isinstance(item, tuple) else (item, None)
        return KpiBlock(
            f"{self.where}, {part}",
            self.fill(label, part),
            self.fill(figure, part),
            None if comment is None else self.fill(comment, part),
        )

    def chart(
        self, source: Any, x: Any, y: Any, kind: str, fmt: Format, alt: str = ""
    ) -> ChartBlock:
        if kind not in charts.KINDS:
            raise ValueError(f"kind must be one of {list(charts.KINDS)}, not {kind!r}")
        self._known(fmt, charts.FORMATS, "fmt")
        content = charts.collect(source, x, y)
        at = f"{self.where}, chart"
        for name, column in content.series.items():
            for index, value in enumerate(column):
                if value is not None and not isinstance(value, Value):
                    found = f"{name}/{content.categories[index]}: {value}"
                    fix = "Chart values must come from loaded data, unformatted."
                    self.deck._note("UNBOUND_NUMBER", at, found, fix)
                    column[index] = None
        for label in content.labels:
            self.deck._problems += self.deck._numbers(label, (), at)
        if len(content.categories) > 40:
            found = f"{len(content.categories)} categories"
            self.deck._note("CROWDED_CHART", at, found, "Filter or group the data.", "warning")
        return ChartBlock(at, content, kind, fmt, alt)

    def table(self, source: Any, columns: Any, fmt: Mapping[str, Format] | None) -> TableBlock:
        """source is a Table or a list of {header: cell} rows."""
        at, fmt = f"{self.where}, table", dict(fmt or {})
        for name, how in fmt.items():
            self._known(how, CELL_FORMATS, f"fmt[{name!r}]")
        if isinstance(source, Table):
            names = list(columns) if columns else source.columns
            headers = list(columns.values()) if isinstance(columns, Mapping) else names
            cells = []
            for name in names:
                shown: list[Any] = list(source.shown(name))
                if fmt.get(name, "raw") != "raw":
                    shown = [
                        value.formatted(fmt[name]) if isinstance(value, Value) else raw
                        for value, raw in zip(source.column(name), shown, strict=True)
                    ]
                cells.append(shown)
            rows = [list(row) for row in zip(*cells, strict=True)]
        else:
            if not isinstance(source, Sequence) or not all(isinstance(r, Mapping) for r in source):
                raise TypeError("table data must be a loaded Table or a list of {header: cell}")
            if columns is not None:
                raise ValueError("columns= is only for a loaded Table")
            names = list(dict.fromkeys(name for row in source for name in row))
            headers = names
            rows = [
                [
                    row[name].formatted(fmt[name])
                    if isinstance(row.get(name), Value) and fmt.get(name, "raw") != "raw"
                    else row.get(name, "")
                    for name in names
                ]
                for row in source
            ]
        if not rows:
            raise ValueError("the table has no rows; check the filter")
        if unknown := fmt.keys() - set(names):
            raise KeyError(f"fmt names unknown columns {sorted(unknown)}. Columns: {names}")
        return TableBlock(
            at,
            [self.fill(header, "table") for header in headers],
            [[self.fill(cell, "table") for cell in row] for row in rows],
        )


class Composed:
    """A slide built from rows of blocks. Rows are stacked in the order they are added."""

    def __init__(self, deck: Deck, slide: Any, where: str, bottom: float) -> None:
        self._deck, self._slide, self._where, self._bottom = deck, slide, where, bottom
        self._made: list[Block] = []
        self._rows: list[tuple[tuple[Block, ...], list[float], float]] = []
        self.done = False

    def __enter__(self) -> Composed:
        return self

    def __exit__(self, failed: object, *_: object) -> None:
        if failed is None and not self.done:
            self._draw()

    def _make(self, values: dict[str, Any], build: Any) -> Any:
        maker = _Maker(self._deck, self._where, values)
        block = build(maker)
        maker.finish()
        self._made.append(block)
        return block

    def text(self, template: Any, **values: Any) -> Block:
        return self._make(values, lambda m: m.text(template))

    def bullets(self, items: Sequence[Any], heading: Any = None, **values: Any) -> Block:
        return self._make(values, lambda m: m.bullets(items, heading))

    def kpi(self, label: Any, figure: Any, comment: Any = None, **values: Any) -> Block:
        item = figure if comment is None else (figure, comment)
        return self._make(values, lambda m: m.kpi(label, item))

    def chart(
        self,
        source: Any,
        x: str | None = None,
        y: str | list[str] | None = None,
        kind: str = "column",
        fmt: Format = "num",
    ) -> Block:
        return self._make({}, lambda m: m.chart(source, x, y, kind, fmt))

    def table(
        self,
        source: Any,
        columns: Any = None,
        fmt: Mapping[str, Format] | None = None,
        **values: Any,
    ) -> Block:
        return self._make(values, lambda m: m.table(source, columns, fmt))

    def stack(self, *blocks: Block, heights: Sequence[float] | None = None) -> Block:
        """Put blocks on top of each other inside one place of a row."""
        shares = self._place(blocks, heights, "heights")
        block = Stack(f"{self._where}, stack", list(blocks), shares)
        self._made.append(block)
        return block

    def row(self, *blocks: Block, widths: Sequence[float] | None = None, height: float = 1) -> None:
        """Add a row. Sizes are relative: widths=[2, 1] makes the first twice as wide."""
        shares = self._place(blocks, widths, "widths")
        if height <= 0:
            raise ValueError("height must be above 0")
        self._rows.append((blocks, shares, height))

    @staticmethod
    def _place(blocks: Sequence[Block], shares: Sequence[float] | None, name: str) -> list[float]:
        if not blocks:
            raise ValueError("give at least one block")
        weights = [1.0] * len(blocks) if shares is None else [float(share) for share in shares]
        if len(weights) != len(blocks) or min(weights) <= 0:
            raise ValueError(f"{name} needs {len(blocks)} numbers above 0, got {shares}")
        for block in blocks:
            if not isinstance(block, Block):
                raise TypeError(
                    f"row() and stack() take blocks made with s.text(), s.bullets(), s.kpi(), "
                    f"s.chart() or s.table(), not {type(block).__name__}. deck.kpi(), deck.chart() "
                    "and the like make a slide of their own and return nothing."
                )
            if block.placed:
                raise ValueError(f"the same block was placed twice ({block.where})")
            block.placed = True
        return weights

    def _draw(self) -> None:
        self.done = True
        for block in self._made:
            if not block.placed:
                fix = "Pass it to row(), or remove it."
                self._deck._note("UNPLACED_BLOCK", block.where, type(block).__name__, fix)
        if not self._rows:
            self._deck._note("EMPTY_SLIDE", self._where, "no rows", "Add content with row().")
            return
        top = TOP
        shares = split(self._bottom - TOP, [height for *_, height in self._rows])
        for (blocks, widths, _), high in zip(self._rows, shares, strict=True):
            draw_row(self._deck, self._slide, blocks, widths, (MARGIN, top, CONTENT, high))
            top += high + 0.3


class Custom:
    """A slide you draw yourself. slide.pptx is the raw python-pptx slide."""

    def __init__(self, deck: Deck, slide: Any, where: str) -> None:
        self.pptx, self._deck, self._where = slide, deck, where

    def __enter__(self) -> Custom:
        return self

    def __exit__(self, *_: object) -> None:
        return None

    def write(
        self,
        shape: Any,
        text: Any,
        size: int = 18,
        bold: bool = False,
        color: str | None = None,
        **values: Any,
    ) -> None:
        """Put text in a shape. Pass data as {placeholders} so it stays traceable."""
        deck, maker = self._deck, _Maker(self._deck, self._where, values)
        rendered = maker.fill(text, shape.name)
        maker.finish()
        colour = (color or deck.theme.ink).lstrip("#").upper()
        deck._put(shape, [(rendered, Style(size, bold, colour, align=None))])
        frame = shape.text_frame
        frame.word_wrap = True
        room = Emu(shape.width - frame.margin_left - frame.margin_right).pt
        tall = Emu(shape.height - frame.margin_top - frame.margin_bottom).pt
        needed = measure.lines(rendered.text, size, max(room, 1), bold)
        if needed * size * measure.LINE_HEIGHT > tall:
            fix = "It may not fit. Enlarge the shape, shorten the text or lower size=."
            where = f"{self._where}, {shape.name}"
            deck._note("TEXT_OVERFLOW", where, rendered.text[:40], fix, "warning")


class Deck:
    """A PowerPoint deck. Add slides in order, then call save().

    Every slide method also takes caption= (a line under the content), notes= (speaker
    notes) and name=value pairs for {name} placeholders in any of its text.
    """

    def __init__(self, theme: str = "ledger", strict: bool | None = None) -> None:
        """strict=None blocks typed numbers once any data file has been loaded."""
        self.theme = themes.get(theme)
        self.strict = strict
        self.pptx = pptx.Presentation()
        self._bound: dict[tuple[int, int, str], Rendered] = {}
        self._charts: dict[tuple[int, int], charts.ChartData] = {}
        self._problems: list[Problem] = []
        self._allowed: dict[str, str] = {}
        self._composed: list[Composed] = []
        self._title = ""
        self._prepare()

    def _prepare(self) -> None:
        """Turn python-pptx's 4:3 template into a 16:9 one with this theme's look."""
        prs, theme = self.pptx, self.theme
        ratio = Inches(WIDE) / prs.slide_width
        prs.slide_width, prs.slide_height = Inches(WIDE), Inches(HIGH)
        master = prs.slide_master
        for page in (master, *master.slide_layouts):
            for shape in page.shapes:
                if shape._element.xpath(".//p:spPr/a:xfrm"):
                    shape.left, shape.width = int(shape.left * ratio), int(shape.width * ratio)
        # Shapes drawn by hand use the theme's defaults, so those must match too
        colours = {"dk1": theme.ink, "lt1": theme.paper, "dk2": theme.muted, "lt2": theme.surface}
        colours |= {f"accent{i}": colour for i, colour in enumerate(theme.series, 1)}
        for rel in master.part.rels.values():
            if rel.reltype.endswith("/theme"):
                part = rel.target_part
                blob = part.blob
                face = f'<a:latin typeface="{theme.font}"'.encode()
                blob = re.sub(rb'<a:latin typeface="[^"]*"', face, blob)
                for name, colour in colours.items():
                    tag = name.encode()
                    new = b'<a:%s><a:srgbClr val="%s"/></a:%s>' % (tag, colour.encode(), tag)
                    blob = re.sub(rb"<a:%s>.*?</a:%s>" % (tag, tag), new, blob, flags=re.S)
                part._blob = blob
        core = prs.core_properties
        core.created = core.modified = datetime(2000, 1, 1)
        core.author = core.last_modified_by = ""

    # Helpers used by blocks

    def _note(self, code: str, where: str, found: str, fix: str, level: str = "error") -> None:
        self._problems.append(Problem(code, where, found, fix, level))

    def _overflow(self, where: str, text: str, over: int, size: int) -> None:
        fix = f"{over} line(s) too long at {size}pt. Shorten it, or split the slide."
        self._note("TEXT_OVERFLOW", where, text[:40], fix)

    def _put(self, shape: Any, parts: Sequence[tuple[Rendered, Style]], notes_of: int = 0) -> None:
        page = -notes_of if notes_of else shape.part.slide_id
        self._bound[(page, shape.shape_id, "")] = write(shape, parts, self.theme.font)

    def _box(self, slide: Any, box: Box, name: str) -> Any:
        shape = slide.shapes.add_textbox(*(Inches(side) for side in box))
        shape.name = name
        self._frame(shape, 0)
        return shape

    @staticmethod
    def _frame(shape: Any, inset: float, anchor: Any = MSO_ANCHOR.TOP) -> None:
        frame = shape.text_frame
        frame.word_wrap, frame.auto_size, frame.vertical_anchor = True, MSO_AUTO_SIZE.NONE, anchor
        for side in ("left", "right", "top", "bottom"):
            setattr(frame, f"margin_{side}", Inches(inset))

    def _line(
        self, text: Rendered, box: Box, sizes: tuple[int, int], where: str, bold: bool, colour: str
    ) -> list[tuple[Rendered, Style]]:
        size, over = measure.fit(text.text, box[2] * 72, box[3] * 72, *sizes, bold)
        if over > 0:
            self._overflow(where, text.text, over, sizes[1])
        return [(text, Style(size, bold, colour))]

    def _open(
        self,
        title: Any,
        caption: Any,
        notes: Any,
        values: dict[str, Any],
        box: Box = (MARGIN, 0.5, CONTENT, 1.1),
        sizes: tuple[int, int] = (30, 22),
        anchor: Any = MSO_ANCHOR.TOP,
        colour: str | None = None,
    ) -> tuple[Any, _Maker]:
        """Start a slide: title, caption and speaker notes. The caller adds the rest."""
        layout = 6 if title is None else 5  # Blank or Title Only
        slide = self.pptx.slides.add_slide(self.pptx.slide_layouts[layout])
        maker = _Maker(self, f"slide {len(self.pptx.slides)}", values)
        if title is not None:
            text = maker.fill(title, "title")
            self._title = self._title or text.text
            shape = slide.shapes.title
            shape.left, shape.top, shape.width, shape.height = (Inches(side) for side in box)
            self._frame(shape, 0, anchor)
            at = f"{maker.where}, title"
            self._put(shape, self._line(text, box, sizes, at, True, colour or self.theme.ink))
        if caption is not None:
            text, place = maker.fill(caption, "caption"), (MARGIN, 6.3, CONTENT, 0.7)
            at = f"{maker.where}, caption"
            parts = self._line(text, place, (16, 12), at, False, self.theme.muted)
            self._put(self._box(slide, place, "Caption"), parts)
        if notes is not None:
            text = maker.fill(notes, "notes")
            shape = slide.notes_slide.notes_placeholder
            self._put(shape, [(text, Style(12))], slide.slide_id)
        return slide, maker

    @staticmethod
    def _area(caption: Any) -> Box:
        return (MARGIN, TOP, CONTENT, (BOTTOM if caption is None else CAPTIONED) - TOP)

    # Ready-made slides

    def title(self, title: Any, subtitle: Any = None, notes: Any = None, **values: Any) -> None:
        """Opening slide."""
        box = (MARGIN, 2.2, CONTENT, 1.7)
        slide, maker = self._open(title, None, notes, values, box, (44, 28), MSO_ANCHOR.BOTTOM)
        self._subtitle(slide, maker, subtitle, self.theme.muted)

    def section(self, title: Any, subtitle: Any = None, notes: Any = None, **values: Any) -> None:
        """Divider between parts of a deck, on a coloured background."""
        box, white = (MARGIN, 2.2, CONTENT, 1.7), "FFFFFF"
        slide, maker = self._open(
            title, None, notes, values, box, (40, 28), MSO_ANCHOR.BOTTOM, white
        )
        slide.background.fill.solid()
        slide.background.fill.fore_color.rgb = RGBColor.from_string(self.theme.band)
        self._subtitle(slide, maker, subtitle, white)

    def _subtitle(self, slide: Any, maker: _Maker, subtitle: Any, colour: str) -> None:
        if subtitle is not None:
            text, box = maker.fill(subtitle, "subtitle"), (MARGIN, 4.1, CONTENT, 1.0)
            at = f"{maker.where}, subtitle"
            parts = self._line(text, box, (20, 16), at, False, colour)
            self._put(self._box(slide, box, "Subtitle"), parts)
        maker.finish()

    def bullets(
        self,
        title: Any,
        items: Sequence[Any],
        caption: Any = None,
        notes: Any = None,
        **values: Any,
    ) -> None:
        """Bullet list. An item may be (text, ["detail", "detail"])."""
        slide, maker = self._open(title, caption, notes, values)
        maker.bullets(items).draw(self, slide, self._area(caption))
        maker.finish()

    def two_columns(
        self,
        title: Any,
        left: tuple[Any, Sequence[Any]],
        right: tuple[Any, Sequence[Any]],
        caption: Any = None,
        notes: Any = None,
        **values: Any,
    ) -> None:
        """Two bullet lists side by side. Each side is ("Heading", ["item", ...])."""
        for side in (left, right):
            if not isinstance(side, tuple) or len(side) != 2:
                raise TypeError('each column must be ("Heading", ["item", ...])')
        slide, maker = self._open(title, caption, notes, values)
        blocks = [maker.bullets(items, heading) for heading, items in (left, right)]
        draw_row(self, slide, blocks, [1, 1], self._area(caption))
        maker.finish()

    def kpi(
        self,
        title: Any,
        cards: Mapping[str, Any],
        caption: Any = None,
        notes: Any = None,
        **values: Any,
    ) -> None:
        """One to four headline figures.

        cards maps a label to a formatted value, or to (value, "short comment").
        """
        if not isinstance(cards, Mapping):
            raise TypeError(
                "deck.kpi() makes a whole slide and takes its cards as a dict: "
                'deck.kpi("Slide title", {"Revenue": revenue.usd_m(), "Growth": growth.pct()}). '
                "Inside `with deck.slide(...) as s:` use s.kpi(label, figure) instead."
            )
        if not 1 <= len(cards) <= 4:
            raise ValueError(f"kpi() takes 1 to 4 cards, not {len(cards)}. Use another slide.")
        slide, maker = self._open(title, caption, notes, values)
        blocks = [maker.kpi(label, item) for label, item in cards.items()]
        draw_row(self, slide, blocks, [1] * len(blocks), (MARGIN, 2.1, CONTENT, 2.9))
        maker.finish()

    def chart(
        self,
        title: Any,
        source: Any,
        x: str | None = None,
        y: str | list[str] | None = None,
        kind: str = "column",
        fmt: Format = "num",
        caption: Any = None,
        notes: Any = None,
        **values: Any,
    ) -> None:
        """An editable chart. source is a Table with x= and y=, or {label: value}."""
        checked = _Maker(self, f"slide {len(self.pptx.slides) + 1}", {})
        block = checked.chart(source, x, y, kind, fmt)  # may raise, so before adding a slide
        slide, maker = self._open(title, caption, notes, values)
        block.alt = slide.shapes.title.text_frame.text
        block.draw(self, slide, self._area(caption))
        maker.finish()

    def table(
        self,
        title: Any,
        source: Any,
        columns: Any = None,
        fmt: Mapping[str, Format] | None = None,
        caption: Any = None,
        notes: Any = None,
        **values: Any,
    ) -> None:
        """An editable table from a Table, or from a list of {header: cell} rows.

        columns picks columns, or renames them: {"revenue": "Revenue"}.
        fmt sets formats: {"revenue": "usd_m"}. Others appear as written in the file.
        """
        slide, maker = self._open(title, caption, notes, values)
        maker.table(source, columns, fmt).draw(self, slide, self._area(caption))
        maker.finish()

    # Slides with more freedom

    def slide(self, title: Any, caption: Any = None, notes: Any = None, **values: Any) -> Composed:
        """Build your own slide from rows of blocks. Use it in a with statement."""
        slide, maker = self._open(title, caption, notes, values)
        maker.finish()
        area = self._area(caption)
        composed = Composed(self, slide, maker.where, area[1] + area[3])
        self._composed.append(composed)
        return composed

    def custom(
        self, title: Any = None, caption: Any = None, notes: Any = None, **values: Any
    ) -> Custom:
        """A slide to draw on with python-pptx. Content starts at 1.75 inches."""
        slide, maker = self._open(title, caption, notes, values)
        maker.finish()
        return Custom(self, slide, maker.where)

    # Checking and saving

    def allow(self, text: str, reason: str = "") -> None:
        """Permit a number that is not data, such as "ISO 27001". Recorded in the proof."""
        self._allowed[text] = reason

    @property
    def _strict(self) -> bool:
        return bool(data.LOADED) if self.strict is None else self.strict

    def _numbers(
        self, text: str, spans: Sequence[tuple[int, int]], where: str, edited: bool = False
    ) -> list[Problem]:
        fix = 'Pass it as a {placeholder} from loaded data, or deck.allow("...") if it is not data.'
        if edited:
            fix = "The text was changed after write(). Put all of a shape's text in one write()."
        return [
            Problem(
                "UNBOUND_NUMBER", where, hit.text, fix, hit.level if self._strict else "warning"
            )
            for hit in check.unbound(text, spans, self._allowed)
        ]

    def _review(self) -> tuple[list[Problem], dict[str, list[dict]]]:
        """Read the whole deck back, checking it and collecting what goes in the proof."""
        problems = list(self._problems)
        for composed in self._composed:
            if not composed.done:
                fix = "Use it as: with deck.slide(...) as s:"
                problems.append(Problem("UNFINISHED_SLIDE", composed._where, "slide", fix))
        found: dict[str, list[dict]] = {"figures": [], "charts": [], "texts": []}
        for item in scan(self.pptx):
            at = {"slide": item.slide, "page": item.page, "shape": item.shape_id}
            if item.kind == "text":
                known = self._bound.get(item.key)
                spans = known.spans if known and known.text == item.text else []
                edited = bool(known and known.spans and not spans)
                places = [(a, b) for a, b, _ in spans]
                problems += self._numbers(item.text, places, item.where, edited)
                found["figures"] += [self._figure(item.slide, shown) for *_, shown in spans]
                if item.text:
                    found["texts"].append(at | {"cell": item.cell, "text": item.text})
            elif item.kind == "chart" and (item.page, item.shape_id) in self._charts:
                content = self._charts[(item.page, item.shape_id)]
                series = {
                    name: [
                        None if v is None else {"value": str(v.number), "from": v.origin}
                        for v in column
                    ]
                    for name, column in content.series.items()
                }
                found["charts"].append(
                    at
                    | {"categories": content.categories, "series": series}
                    | {"sources": sorted(content.sources)}
                )
            else:
                code = "UNVERIFIED_CHART" if item.kind == "chart" else "UNVERIFIED_IMAGE"
                fix = "Its numbers can't be traced. Check them by hand."
                problems.append(Problem(code, item.where, item.kind, fix, "warning"))
        return list(dict.fromkeys(problems)), found

    @staticmethod
    def _figure(slide: int, shown: Shown) -> dict:
        return {
            "slide": slide,
            "shown": shown.text,
            "value": shown.raw,
            "from": shown.origin,
            "sources": sorted(shown.sources),
        }

    def check(self) -> list[Problem]:
        """Every problem in the deck so far, without saving."""
        return self._review()[0]

    def save(self, path: str | Path) -> Saved:
        """Write the deck and its proof file, or raise DocumerError and write nothing."""
        path = Path(path)
        if path.suffix.lower() != ".pptx":
            raise ValueError(f"Save to a .pptx file, not {path.name}")
        if not len(self.pptx.slides):
            raise ValueError("The deck has no slides")
        problems, found = self._review()
        errors = [p for p in problems if p.level == "error"]
        if errors:
            raise DocumerError(errors)
        self.pptx.core_properties.title = self._title
        buffer = io.BytesIO()
        self.pptx.save(buffer)
        content = normalise(buffer.getvalue())
        used = {s for entry in [*found["figures"], *found["charts"]] for s in entry["sources"]}
        proof = {
            "proof_version": 1,
            "document": path.name,
            "content_sha256": content_hash(content),
            "strict": self._strict,
            "sources": [{"file": n, "sha256": data.LOADED[n][1]} for n in sorted(used)],
            "allowed": [{"text": t, "reason": r} for t, r in self._allowed.items()],
            "warnings": [str(p) for p in problems],
            **found,
        }
        proof_path = path.with_suffix(".proof.json")
        path.write_bytes(content)
        text = json.dumps(proof, indent=1, ensure_ascii=False) + "\n"
        proof_path.write_text(text, encoding="utf-8", newline="\n")
        plotted = [v for chart in found["charts"] for col in chart["series"].values() for v in col]
        traced = len(found["figures"]) + sum(value is not None for value in plotted)
        return Saved(path, proof_path, traced, problems)
