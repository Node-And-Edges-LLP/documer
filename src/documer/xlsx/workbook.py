"""The Workbook: report sheets with real numbers in the cells, and native charts."""

from __future__ import annotations

import io
from collections.abc import Mapping, Sequence
from dataclasses import dataclass
from decimal import Decimal, InvalidOperation
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.properties import PageSetupProperties

from .. import measure, themes
from ..content import number_format, numeric_columns
from ..data import parse_number, written_code
from ..document import Document, Filler, check_cards
from ..errors import Problem
from ..package import normalise
from ..templates import Rendered
from ..values import Format, Value
from . import charts, scan

DATA = "Chart data"
SPAN = 8  # text runs over columns A to H
CHAR = 5.25  # points in one unit of column width
NARROW, WIDEST = 11.0, 45.0  # column widths


@dataclass
class _Cell:
    text: Rendered
    value: str | int | float | None
    checked: bool = False  # chart labels, which were checked when they were collected


def _cell_value(text: Rendered) -> tuple[str | int | float, str]:
    """A real number and its format when the text is just a number, otherwise the text."""
    whole = text.text
    code = written_code(whole)
    raw: Any = None
    if len(text.spans) == 1 and text.spans[0][:2] == (0, len(whole)):
        shown = text.spans[0][2]
        code, raw = shown.code, shown.raw
    if not code:
        return whole, "@"
    number = parse_number(raw or whole)
    if number is None:
        try:
            number = Decimal(raw)  # such as 1E+7
        except InvalidOperation:
            return whole, "@"
    return _plain(number), code


def _plain(number: Decimal) -> int | float:
    return int(number) if number == number.to_integral_value() else float(number)


class Workbook(Document):
    """An Excel workbook. Add content in order, then call save().

    sheet() starts a new sheet. The other methods take the same arguments as those of Deck
    and add to the current sheet. title= may be None.
    """

    _NAME = "book"
    _SUFFIX = ".xlsx"

    def __init__(self, strict: bool | None = None) -> None:
        """strict=None blocks typed numbers once any data file has been loaded."""
        super().__init__(strict)
        self.theme = themes.get("ledger")
        self.openpyxl = openpyxl.Workbook()
        self.openpyxl.remove(self.openpyxl.active)  # type: ignore[arg-type]
        self._sheet: Any = None
        self._row = 1
        self._blocks = 0
        self._title = ""
        self._cells: dict[str, _Cell] = {}
        self._across: list[tuple[Any, int, str, int, bool]] = []  # text over several columns
        self._drawn: list[tuple[str, Any]] = []

    # Helpers

    def _start(self, values: dict[str, Any]) -> Filler:
        if self._sheet is None:
            self.sheet("Report")
        self._blocks += 1
        return Filler(self, f"{self._sheet.title}, block {self._blocks}", values)

    def _put(
        self,
        sheet: Any,
        row: int,
        column: int,
        text: Rendered,
        size: int = 10,
        bold: bool = False,
        colour: str | None = None,
        typed: bool = True,
        checked: bool = False,
        **align: Any,
    ) -> Any:
        """Write a cell. typed=False keeps a number in it as text, for headings and labels."""
        value, code = _cell_value(text) if typed else (text.text, "@")
        cell = sheet.cell(row, column)
        cell.value = value if text.text else None
        if isinstance(value, str):
            cell.data_type = "s"  # otherwise text such as "=A1" would run as a formula
            code = "General"
        cell.number_format = code
        cell.font = Font("Arial", size, bold, color=colour or self.theme.ink)
        cell.alignment = Alignment(**{"vertical": "center", **align})
        self._cells[f"{sheet.title}!{cell.coordinate}"] = _Cell(text, cell.value, checked)
        return cell

    def _line(
        self,
        text: Rendered,
        size: int = 10,
        bold: bool = False,
        colour: str | None = None,
        indent: int = 0,
    ) -> None:
        """Text over columns A to H, wrapped."""
        sheet, row = self._sheet, self._row
        self._put(
            sheet, row, 1, text, size, bold, colour, typed=False,
            wrap_text=True, vertical="top", indent=indent,
        )  # fmt: skip
        sheet.merge_cells(start_row=row, end_row=row, start_column=1, end_column=SPAN)
        self._across.append((sheet, row, text.text, size, bold))
        self._row += 1

    def _heading(self, filler: Filler, title: Any) -> None:
        if self._row > 1:
            self._row += 1
        if title is not None:
            text = filler.fill(title, "title")
            self._title = self._title or text.text
            self._line(text, 12, True)

    def _caption(self, filler: Filler, caption: Any) -> None:
        if caption is not None:
            self._line(filler.fill(caption, "caption"), 9, colour=self.theme.muted)

    def _under(self, cell: Any, style: str = "thin") -> None:
        cell.border = Border(bottom=Side(style, self.theme.rule))  # type: ignore[arg-type]

    # Content

    def sheet(self, name: str) -> None:
        """Start a new sheet. What follows goes there."""
        book = self.openpyxl
        if not 1 <= len(name) <= 31 or set(name) & set("[]:*?/\\") or name.strip("'") != name:
            raise ValueError(f"a sheet name has 1 to 31 characters and none of []:*?/\\: {name!r}")
        if name.lower() in {DATA.lower(), "history", *(each.lower() for each in book.sheetnames)}:
            raise ValueError(f"there is already a sheet {name!r}, or Excel reserves the name")
        before = book.sheetnames.index(DATA) if DATA in book.sheetnames else None
        self._sheet, self._row = self._new(name, before), 1

    def _new(self, name: str, before: int | None = None) -> Any:
        sheet = self.openpyxl.create_sheet(name, before)
        sheet.sheet_view.showGridLines = False
        sheet.page_setup.paperSize, sheet.page_setup.fitToHeight = sheet.PAPERSIZE_A4, 0
        sheet.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
        return sheet

    def title(self, title: Any, subtitle: Any = None, **values: Any) -> None:
        """A large title."""
        filler = self._start(values)
        text = filler.fill(title, "title")
        self._title = text.text
        self._line(text, 18, True)
        if subtitle is not None:
            self._line(filler.fill(subtitle, "subtitle"), 11, colour=self.theme.muted)
        filler.finish()

    def section(self, title: Any, subtitle: Any = None, **values: Any) -> None:
        """A heading that starts a new part of the sheet."""
        filler = self._start(values)
        self._row += 1 if self._row > 1 else 0
        self._line(filler.fill(title, "title"), 14, True, self.theme.accent)
        if subtitle is not None:
            self._line(filler.fill(subtitle, "subtitle"), colour=self.theme.muted)
        filler.finish()

    def text(self, text: Any, title: Any = None, **values: Any) -> None:
        """A paragraph."""
        filler = self._start(values)
        if title is not None:
            self._heading(filler, title)
        self._line(filler.fill(text, "text"))
        filler.finish()

    def bullets(self, title: Any, items: Sequence[Any], caption: Any = None, **values: Any) -> None:
        """Bullet list. An item may be (text, ["detail", "detail"])."""
        filler = self._start(values)
        self._heading(filler, title)
        for text, level in filler.items(items):
            spans = [(a + 2, b + 2, shown) for a, b, shown in text.spans]
            self._line(Rendered(f"• {text.text}", spans), indent=2 * (level - 1))
        self._caption(filler, caption)
        filler.finish()

    def kpi(self, title: Any, cards: Mapping[str, Any], caption: Any = None, **values: Any) -> None:
        """One to four headline figures, one per row: label, figure, comment."""
        check_cards(cards, self._NAME)
        filler = self._start(values)
        self._heading(filler, title)
        for label, item in cards.items():
            name, figure, comment = filler.card(label, item)
            row, muted = self._row, self.theme.muted
            made = [
                self._put(self._sheet, row, 1, name, colour=muted, typed=False),
                self._put(
                    self._sheet, row, 2, figure, 14, True, self.theme.accent, horizontal="right"
                ),
                self._put(
                    self._sheet, row, 3, comment or Rendered(""), 9, colour=muted, typed=False,
                    indent=1,
                ),
            ]  # fmt: skip
            for cell in made:
                self._under(cell)
            self._sheet.row_dimensions[row].height = 24
            self._row += 1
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
        """A table with real numbers in its cells, so Excel can calculate with them.

        columns picks columns, or renames them: {"revenue": "Revenue"}.
        fmt sets formats: {"revenue": "usd_m"}. Others appear as written in the file.
        """
        filler = self._start(values)
        headers, rows = filler.table_data(source, columns, fmt)
        self._heading(filler, title)
        self._grid(self._sheet, self._row, headers, rows)
        self._row += len(rows) + 1
        self._caption(filler, caption)
        filler.finish()

    def _grid(
        self,
        sheet: Any,
        top: int,
        headers: list[Rendered],
        rows: list[list[Rendered]],
        labels: bool = False,
    ) -> None:
        """Header and rows. labels=True is for chart data: names stay text, already checked."""
        aligned: list[dict[str, Any]] = [
            {"horizontal": "right", "wrap_text": False}
            if numeric
            # Set apart from the numbers of the column before
            else {"horizontal": "left", "indent": min(index, 1), "wrap_text": True}
            for index, numeric in enumerate(numeric_columns(rows))
        ]
        for index, header in enumerate(headers):
            cell = self._put(
                sheet, top, index + 1, header, bold=True, typed=False, checked=labels,
                **aligned[index],
            )  # fmt: skip
            cell.fill = PatternFill("solid", self.theme.surface)
            self._under(cell, "medium")
        for r, row in enumerate(rows, top + 1):
            for index, text in enumerate(row):
                name = labels and index == 0
                cell = self._put(
                    sheet, r, index + 1, text, typed=not name, checked=name,
                    **aligned[index],
                )  # fmt: skip
                self._under(cell)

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
        """An editable chart. source is a Table with x= and y=, or {label: value}.

        The numbers it draws are on the sheet "Chart data".
        """
        filler = self._start(values)
        data = filler.chart_data(source, x, y, kind, fmt)
        self._heading(filler, title)
        where = f"{self._sheet.title}!A{self._row}"
        store = self.openpyxl[DATA] if DATA in self.openpyxl.sheetnames else self._new(DATA)
        top = store.max_row + 2 if store.max_row > 1 else 1
        columns = [[self._point(v, fmt) for v in column] for column in data.series.values()]
        names = [Rendered(name) for name in data.categories]
        rows = [list(row) for row in zip(names, *columns, strict=True)]
        headers = [Rendered(where), *(Rendered(name) for name in data.series)]
        self._grid(store, top, headers, rows, labels=True)
        code = number_format(fmt)
        drawn = charts.make(store, top, len(rows), len(columns), kind, code, self.theme)
        self._sheet.add_chart(drawn, f"A{self._row}")
        self._drawn.append((self._sheet.title, drawn))
        self._row += charts.ROWS
        self._caption(filler, caption)
        filler.finish()

    @staticmethod
    def _point(value: Value | None, fmt: Format) -> Rendered:
        if value is None:
            return Rendered("")  # a gap in the data
        shown = value.formatted(fmt)
        return Rendered(shown.text, [(0, len(shown.text), shown)])

    def write(self, cell: str, text: Any, **values: Any) -> None:
        """Put text or a formatted value in a cell such as "J4" of the current sheet."""
        filler = self._start(values)
        place = self._sheet[cell]
        self._put(self._sheet, place.row, place.column, filler.fill(text, cell))
        filler.finish()

    # Checking and saving

    def _empty(self) -> bool:
        return not any(True for _ in scan.cells(self.openpyxl))

    def _review(self) -> tuple[list[Problem], dict[str, list[dict]]]:
        """Read the whole workbook back, so cells written with openpyxl are checked too."""
        problems = list(self._problems)
        found: dict[str, list[dict]] = {"figures": [], "charts": [], "cells": []}
        for name in self.openpyxl.sheetnames:
            problems += self._numbers(name, (), f"sheet {name}")
        for where, cell in scan.cells(self.openpyxl):
            known = self._cells.get(where)
            if known and known.value != cell.value:
                known = None  # changed with openpyxl after it was written
            if cell.data_type == "f":
                fix = "Its result can't be traced. Check it by hand."
                problem = Problem("UNVERIFIED_FORMULA", where, str(cell.value)[:40], fix, "warning")
                problems.append(problem)
            elif known is None:
                problems += self._numbers(str(cell.value), (), where)
            elif not known.checked:
                spans = [(a, b) for a, b, _ in known.text.spans]
                problems += self._numbers(known.text.text, spans, where)
            if known:
                found["figures"] += [
                    self._figure({"cell": where}, shown) for *_, shown in known.text.spans
                ]
            entry: dict[str, Any] = {"cell": where, "value": cell.value}
            if scan.is_number(cell):
                entry["format"] = cell.number_format
            elif not isinstance(cell.value, (str, bool)):
                entry["value"] = str(cell.value)  # dates
            found["cells"].append(entry)
        ours = [id(chart) for _, chart in self._drawn]
        for sheet in self.openpyxl.worksheets:
            for chart in sheet._charts:  # type: ignore[attr-defined]
                refs = scan.chart_refs(chart) if id(chart) in ours else []
                if refs:
                    found["charts"].append({"sheet": sheet.title, "draws": refs, "sources": []})
                else:
                    fix = "Its numbers can't be traced. Check them by hand."
                    where = f"sheet {sheet.title}"
                    problems.append(Problem("UNVERIFIED_CHART", where, "chart", fix, "warning"))
            for _ in sheet._images:  # type: ignore[attr-defined]
                fix = "Its numbers can't be traced. Check them by hand."
                where = f"sheet {sheet.title}"
                problems.append(Problem("UNVERIFIED_IMAGE", where, "image", fix, "warning"))
        return list(dict.fromkeys(problems)), found

    def _fit(self) -> None:
        """Set column widths and row heights, which Excel doesn't do by itself on opening."""
        merged = {(sheet.title, row) for sheet, row, *_ in self._across}
        needs: dict[tuple[str, int], float] = {}
        cells = []
        for where, known in self._cells.items():
            title, _, at = where.rpartition("!")
            cell = self.openpyxl[title][at]
            if (title, cell.row) in merged and cell.column == 1:
                continue
            cells.append((title, cell, known.text.text))
            if (title, cell.column) == (title, 3) and cell.font.size == 9:
                continue  # KPI comments may run over the empty cells beside them
            wide = measure.width(known.text.text, cell.font.size, cell.font.bold) / CHAR + 3
            key = (title, cell.column)
            needs[key] = max(needs.get(key, NARROW), min(wide, WIDEST))
        for (title, column), wide in needs.items():
            self.openpyxl[title].column_dimensions[get_column_letter(column)].width = wide
        for title, cell, text in cells:
            if cell.alignment.wrap_text and text:
                room = (needs[(title, cell.column)] - 1.5) * CHAR
                self._grow(self.openpyxl[title], cell.row, text, cell.font.size, room,
                           cell.font.bold)  # fmt: skip
        for sheet, row, text, size, bold in self._across:
            columns = range(1, SPAN + 1)
            room = sum(needs.get((sheet.title, c), 13.0) for c in columns) * CHAR - 12
            self._grow(sheet, row, text, size, room, bold)

    @staticmethod
    def _grow(sheet: Any, row: int, text: str, size: float, room: float, bold: bool) -> None:
        high = min(measure.lines(text, size, room, bold) * size * 1.3 + 4, 409)
        line = sheet.row_dimensions[row]
        line.height = max(line.height or 15, high)

    def _build(self, found: dict[str, list[dict]]) -> bytes:
        self._fit()
        self.openpyxl.properties.title, self.openpyxl.properties.creator = self._title, "Documer"
        self.openpyxl.active = 0
        buffer = io.BytesIO()
        self.openpyxl.save(buffer)
        return normalise(buffer.getvalue())
