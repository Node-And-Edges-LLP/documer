"""What every document type shares: filling text, collecting problems, and saving with a proof."""

from __future__ import annotations

from collections.abc import Mapping, Sequence
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from . import check, content, data, package, proof
from .content import ChartData
from .data import Table
from .errors import DocumerError, Problem
from .templates import Rendered, render
from .values import Format, Shown, Value, money_format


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


class Filler:
    """Turns the arguments of one call into traced content, noting every problem."""

    def __init__(self, document: Document, where: str, values: dict[str, Any]) -> None:
        self.document, self.where, self.values = document, where, values
        self.used: set[str] = set()

    def fill(self, template: Any, part: str) -> Rendered:
        where = f"{self.where}, {part}"
        return render(template, self.values, where, self.document._problems, self.used)

    def finish(self) -> None:
        for name in sorted(self.values.keys() - self.used):
            fix = f"Add {{{name}}} to the text, or remove the argument."
            if name in ("size", "bold", "color", "font", "align", "font_size"):
                fix = f"There is no {name}= here, remove it. Documer picks sizes and colours."
            self.document._note("UNUSED_VALUE", self.where, name, fix)

    @staticmethod
    def _known(fmt: Format, names: Any, what: str) -> None:
        if isinstance(fmt, tuple):
            money_format(fmt)  # raises if it is wrong
        elif fmt not in names:
            raise ValueError(f'{what} must be one of {list(names)} or ("€", "M"), not {fmt!r}')

    def items(self, items: Any) -> list[tuple[Rendered, int]]:
        """Bullets as text and level, 1 or 2."""
        if isinstance(items, str) or not isinstance(items, Sequence):
            raise TypeError('bullets need a list: ["first", ("second", ["detail"])]')
        filled = []
        for item in items:
            main, details = item if isinstance(item, tuple) else (item, [])
            if isinstance(details, str):
                details = [details]
            filled.append((self.fill(main, "bullets"), 1))
            filled += [(self.fill(detail, "bullets"), 2) for detail in details]
        return filled

    def card(self, label: Any, item: Any) -> tuple[Rendered, Rendered, Rendered | None]:
        """A KPI card: label, figure and comment."""
        part = f"card {str(label)!r}"
        figure, comment = item if isinstance(item, tuple) else (item, None)
        return (
            self.fill(label, part),
            self.fill(figure, part),
            None if comment is None else self.fill(comment, part),
        )

    def chart_data(self, source: Any, x: Any, y: Any, kind: str, fmt: Format) -> ChartData:
        if kind not in content.KINDS:
            raise ValueError(f"kind must be one of {list(content.KINDS)}, not {kind!r}")
        self._known(fmt, content.FORMATS, "fmt")
        chart = content.collect(source, x, y)
        at = f"{self.where}, chart"
        for name, column in chart.series.items():
            for index, value in enumerate(column):
                if value is not None and not isinstance(value, Value):
                    found = f"{name}/{chart.categories[index]}: {value}"
                    fix = "Chart values must come from loaded data, unformatted."
                    self.document._note("UNBOUND_NUMBER", at, found, fix)
                    column[index] = None
        for label in chart.labels:
            self.document._problems += self.document._numbers(label, (), at)
        if len(chart.categories) > 40:
            found = f"{len(chart.categories)} categories"
            fix = "Filter or group the data."
            self.document._note("CROWDED_CHART", at, found, fix, "warning")
        return chart

    def table_data(
        self, source: Any, columns: Any, fmt: Mapping[str, Format] | None
    ) -> tuple[list[Rendered], list[list[Rendered]]]:
        """Headers and rows. source is a Table or a list of {header: cell} rows."""
        fmt = dict(fmt or {})
        for name, how in fmt.items():
            self._known(how, content.CELL_FORMATS, f"fmt[{name!r}]")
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
        return (
            [self.fill(header, "table") for header in headers],
            [[self.fill(cell, "table") for cell in row] for row in rows],
        )


def check_cards(cards: Any, name: str) -> None:
    """Refuse cards given in another shape than kpi() takes, with an example that works."""
    if not isinstance(cards, Mapping):
        raise TypeError(
            f"{name}.kpi() takes its cards as a dict: "
            f'{name}.kpi("Title", {{"Revenue": revenue.usd_m(), "Growth": growth.pct()}}).'
        )
    if not 1 <= len(cards) <= 4:
        raise ValueError(f"kpi() takes 1 to 4 cards, not {len(cards)}. Use another call.")


class Document:
    """Base of Deck, Pdf, Word and Workbook."""

    _NAME = "document"  # what examples in messages call it
    _SUFFIX = ""

    def __init__(self, strict: bool | None = None) -> None:
        """strict=None blocks typed numbers once any data file has been loaded."""
        self.strict = strict
        self._problems: list[Problem] = []
        self._allowed: dict[str, str] = {}

    def _note(self, code: str, where: str, found: str, fix: str, level: str = "error") -> None:
        self._problems.append(Problem(code, where, found, fix, level))

    def allow(self, text: str, reason: str = "") -> None:
        """Permit a number that is not data, such as "ISO 27001". Recorded in the proof."""
        self._allowed[text] = reason

    @property
    def _strict(self) -> bool:
        return bool(data.LOADED) if self.strict is None else self.strict

    def _numbers(
        self, text: str, spans: Sequence[tuple[int, int]], where: str, edited: bool = False
    ) -> list[Problem]:
        fix = (
            "Pass it as a {placeholder} from loaded data, "
            f'or {self._NAME}.allow("...") if it is not data.'
        )
        if edited:
            fix = "The text was changed after write(). Put all of a shape's text in one write()."
        return [
            Problem(
                "UNBOUND_NUMBER", where, hit.text, fix, hit.level if self._strict else "warning"
            )
            for hit in check.unbound(text, spans, self._allowed)
        ]

    @staticmethod
    def _figure(at: dict[str, Any], shown: Shown) -> dict[str, Any]:
        return at | {
            "shown": shown.text,
            "value": shown.raw,
            "from": shown.origin,
            "sources": sorted(shown.sources),
        }

    @staticmethod
    def _plotted(at: dict[str, Any], chart: ChartData) -> dict[str, Any]:
        """A chart's entry in the proof."""
        series = {
            name: [
                None if v is None else {"value": str(v.number), "from": v.origin} for v in column
            ]
            for name, column in chart.series.items()
        }
        return at | {
            "categories": chart.categories,
            "series": series,
            "sources": sorted(chart.sources),
        }

    # Each document type provides these

    def _empty(self) -> bool:
        raise NotImplementedError

    def _review(self) -> tuple[list[Problem], dict[str, list[dict]]]:
        """Every problem, and what goes in the proof: at least "figures" and "charts"."""
        raise NotImplementedError

    def _build(self, found: dict[str, list[dict]]) -> bytes:
        """The finished file. May add to what goes in the proof."""
        raise NotImplementedError

    def check(self) -> list[Problem]:
        """Every problem so far, without saving."""
        return self._review()[0]

    def save(self, path: str | Path) -> Saved:
        """Write the document and its proof file, or raise DocumerError and write nothing."""
        path = Path(path)
        if path.suffix.lower() != self._SUFFIX:
            raise ValueError(f"Save to a {self._SUFFIX} file, not {path.name}")
        if str(path.resolve()) in {loaded for loaded, _ in data.LOADED.values()}:
            raise ValueError(f"{path.name} is a loaded data file, so save under another name")
        if self._empty():
            raise ValueError(f"The {self._NAME} has no content")
        problems, found = self._review()
        errors = [p for p in problems if p.level == "error"]
        if errors:
            raise DocumerError(errors)
        built = self._build(found)
        used = {s for entry in [*found["figures"], *found["charts"]] for s in entry["sources"]}
        record = {
            "proof_version": proof.VERSION,
            "document": path.name,
            "content_sha256": package.fingerprint(built),
            "strict": self._strict,
            "sources": [{"file": n, "sha256": data.LOADED[n][1]} for n in sorted(used)],
            "allowed": [{"text": t, "reason": r} for t, r in self._allowed.items()],
            "warnings": [str(p) for p in problems],
            **found,
        }
        path.write_bytes(built)
        return Saved(path, proof.write(path, record), proof.count(record), problems)
