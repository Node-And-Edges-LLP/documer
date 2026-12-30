"""Loading data files into tables whose cells know where they came from."""

from __future__ import annotations

import csv
import hashlib
import io
import re
from datetime import date, datetime, time
from decimal import Decimal
from pathlib import Path
from typing import Any

import openpyxl

from .values import Shown, Text, Value

MAX_BYTES = 20 * 1024 * 1024
_NUMBER = re.compile(r"[$€£₹¥]?(\d{1,3}(?:,\d{3})+|\d+)?(\.\d+)?%?")

# Every file loaded in this process: name -> (path, sha256). A deck is strict about typed
# numbers once data exists, and the proof file lists these hashes.
LOADED: dict[str, tuple[str, str]] = {}


def parse_number(text: str) -> Decimal | None:
    """Read 1,234.5  $1,200  12%  (500)  -3. Anything ambiguous stays text."""
    body = text.strip()
    negative = body.startswith("(") and body.endswith(")")
    if negative:
        body = body[1:-1].strip()
    if body[:1] in ("-", "\u2212"):
        negative, body = not negative, body[1:]
    match = _NUMBER.fullmatch(body)
    if not match or not (match[1] or match[2]):
        return None
    if match[1] and len(match[1]) > 1 and match[1].startswith("0"):
        return None  # 00123 is an identifier, not a quantity
    number = Decimal((match[1] or "0").replace(",", "") + (match[2] or ""))
    number = number / 100 if body.endswith("%") else number
    return -number if negative else number


def written_code(text: str) -> str:
    """The Excel number format that shows a number as it was written, or "" for text."""
    body = text.strip()
    if parse_number(body) is None or sum(char.isdigit() for char in body) > 15:
        return ""  # Excel keeps 15 digits, so a longer number would be changed
    digits = body.strip("()-\u2212%")
    symbol = digits[0] if digits[0] in "$€£₹¥" else ""
    places = len(digits.partition(".")[2])
    code = ("#,##0" if "," in digits else "0") + (f".{'0' * places}" if places else "")
    code = (f'"{symbol}"' if symbol else "") + code + ("%" if "%" in body else "")
    return f"{code};({code})" if body.startswith("(") else code


class Table:
    """Rows of a data file. Read a cell with table["row key", "column"]."""

    def __init__(
        self,
        name: str,
        columns: list[str],
        rows: list[tuple[str, dict[str, str]]],
        source: str,
        key: str | None = None,
    ) -> None:
        self.name, self.columns, self.source, self.key = name, columns, source, key
        self._rows = rows

    def __repr__(self) -> str:
        return f"Table({self.name}, columns={self.columns}, keys={self.keys[:20]})"

    def __len__(self) -> int:
        return len(self._rows)

    @property
    def keys(self) -> list[str]:
        """Row keys, traceable like any cell. Without key=, rows are numbered from 1."""
        if self.key is None:
            return [label for label, _ in self._rows]
        sources = frozenset({self.source})
        at = f"{self.name}[{{}}].{self.key}"
        return [Text.make(label, at.format(label), sources) for label, _ in self._rows]

    def _require(self, column: str) -> None:
        if column not in self.columns:
            raise KeyError(f"{self.name} has no column {column!r}. Columns: {self.columns}")

    def _cell(self, label: str, row: dict[str, str], column: str) -> Value | Text:
        raw, origin = row[column], f"{self.name}[{label}].{column}"
        number = parse_number(raw)
        sources = frozenset({self.source})
        if number is None or column == self.key:
            return Text.make(raw, origin, sources)
        return Value(number, origin, sources)

    def __getitem__(self, at: tuple[Any, str]) -> Any:
        if isinstance(at, str) and at in self.columns:
            raise KeyError(f'Use .sum("{at}"), .avg("{at}") or .column("{at}") for a whole column')
        if not isinstance(at, tuple) or len(at) != 2:
            raise KeyError(f'Use {self.name}["row key", "column"]')
        label, column = str(at[0]), at[1]
        self._require(column)
        for found, row in self._rows:
            if found == label:
                return self._cell(found, row, column)
        raise KeyError(f"{self.name} has no row {label!r}. Rows: {self.keys[:20]}")

    def column(self, column: str) -> list[Any]:
        self._require(column)
        return [self._cell(label, row, column) for label, row in self._rows]

    def raw(self, column: str) -> list[str]:
        """A column exactly as written in the file, for chart labels."""
        self._require(column)
        return [row[column] for _, row in self._rows]

    def shown(self, column: str) -> list[Shown]:
        """A column exactly as written in the file, traceable, for tables."""
        self._require(column)
        sources = frozenset({self.source})
        return [
            Shown(
                row[column],
                f"{self.name}[{label}].{column}",
                row[column],
                sources,
                "" if column == self.key else written_code(row[column]),
            )
            for label, row in self._rows
        ]

    def unique(self, column: str) -> list[Text]:
        """Distinct values of a column in file order, for looping over groups."""
        self._require(column)
        seen = dict.fromkeys(row[column] for _, row in self._rows)
        sources = frozenset({self.source})
        return [Text.make(text, f"{self.name}.{column}", sources) for text in seen]

    def filter(self, **where: Any) -> Table:
        """Keep rows matching every column=value (or column=[values])."""
        wanted: dict[str, set[str]] = {}
        for column, match in where.items():
            self._require(column)
            many = isinstance(match, (list, tuple, set))
            wanted[column] = {str(m) for m in match} if many else {str(match)}
        rows = [(k, r) for k, r in self._rows if all(r[c] in w for c, w in wanted.items())]
        conditions = ", ".join(f"{c}={'|'.join(sorted(w))}" for c, w in wanted.items())
        return Table(f"{self.name}({conditions})", self.columns, rows, self.source, self.key)

    def _numbers(self, column: str) -> list[Decimal]:
        numbers = []
        for label, row in self._rows:
            if not row[column].strip():
                continue
            number = parse_number(row[column])
            if number is None:
                raise ValueError(f"{self.name}[{label}].{column} is {row[column]!r}, not a number")
            numbers.append(number)
        if not numbers:
            raise ValueError(f"{self.name} has no numbers in {column!r}; check the filter")
        return numbers

    def sum(self, column: str) -> Value:
        self._require(column)
        total = sum(self._numbers(column), Decimal(0))
        return Value(total, f"sum({self.name}.{column})", frozenset({self.source}))

    def avg(self, column: str) -> Value:
        """Mean of the non-empty cells."""
        self._require(column)
        numbers = self._numbers(column)
        mean = sum(numbers, Decimal(0)) / len(numbers)
        return Value(mean, f"avg({self.name}.{column})", frozenset({self.source}))

    def count(self) -> Value:
        return Value(Decimal(len(self)), f"count({self.name})", frozenset({self.source}))


def _csv_records(data: bytes) -> list[list[str]]:
    return list(csv.reader(io.StringIO(data.decode("utf-8-sig"), newline=""), strict=True))


def _cell_text(cell: Any) -> str:
    """An Excel cell as text, without the float noise of 4820000.0 or 1e-07."""
    if cell is None:
        return ""
    if isinstance(cell, bool):
        return str(cell).upper()
    if isinstance(cell, (int, float)):
        text = format(Decimal(repr(cell)), "f")
        return text.rstrip("0").rstrip(".") if "." in text else text
    if isinstance(cell, datetime):
        return cell.date().isoformat() if cell.time() == time() else cell.isoformat(" ")
    if isinstance(cell, date):
        return cell.isoformat()
    return str(cell)


def _xlsx_records(data: bytes, name: str, sheet: str | None) -> list[list[str]]:
    values = openpyxl.load_workbook(io.BytesIO(data), data_only=True)
    formulas = openpyxl.load_workbook(io.BytesIO(data))
    names = [page.title for page in values.worksheets]
    if sheet is None and len(names) > 1:
        raise ValueError(f"{name} has several sheets, so pass sheet=. Sheets: {names}")
    if sheet is not None and sheet not in names:
        raise KeyError(f"{name} has no sheet {sheet!r}. Sheets: {names}")
    shown, typed = values[sheet or names[0]], formulas[sheet or names[0]]
    records = []
    for row, sources in zip(shown.iter_rows(), typed.iter_rows(), strict=True):
        record = []
        for cell, source in zip(row, sources, strict=True):
            if cell.value is None and source.data_type == "f":
                raise ValueError(
                    f"{name} cell {source.coordinate} is a formula with no saved result. "
                    "Open the file in Excel, save it, and try again."
                )
            record.append(_cell_text(cell.value))
        records.append(record)
    return records


def load(
    path: str | Path, key: str | None = None, sheet: str | None = None, header: int = 1
) -> Table:
    """Load a CSV or Excel file.

    key names the column that identifies each row. header is the row number holding the
    column names, for files with a title above the table.
    """
    path = Path(path)
    kind = path.suffix.lower()
    if kind not in (".csv", ".xlsx"):
        raise ValueError(f"Only .csv and .xlsx are supported, not {path.name}")
    if sheet is not None and kind == ".csv":
        raise ValueError("sheet= is only for .xlsx files")
    data = path.read_bytes()
    if len(data) > MAX_BYTES:
        raise ValueError(f"{path.name} is over {MAX_BYTES // 1024 // 1024} MB")
    records = _csv_records(data) if kind == ".csv" else _xlsx_records(data, path.name, sheet)
    if header < 1:
        raise ValueError("header is a row number, starting from 1")
    names = [cell.strip() for cell in records[header - 1]] if len(records) >= header else []
    body = [record for record in records[header:] if any(cell.strip() for cell in record)]
    if kind == ".xlsx":  # sheets often carry formatted but empty columns
        kept = [i for i, n in enumerate(names) if n or any(r[i].strip() for r in body)]
        names, body = [names[i] for i in kept], [[r[i] for i in kept] for r in body]
    if not names or not body:
        raise ValueError(f"{path.name} needs a header row and at least one data row")
    if "" in names:
        # The names are most likely in the first row where every cell is filled
        full = (i for i, record in enumerate(records, 1) if all(cell.strip() for cell in record))
        likely = next((i for i in full if i != header), None)
        hint = "Give every column a name."
        if likely:
            hint = f"Is it header={likely}? That row is {records[likely - 1]}"
        raise ValueError(f"{path.name} row {header} has a column without a name: {names}. {hint}")
    if len(set(names)) != len(names):
        raise ValueError(f"{path.name} has duplicate column names: {names}")
    if key is not None and key not in names:
        raise KeyError(f"{path.name} has no column {key!r}. Columns: {names}")
    rows: list[tuple[str, dict[str, str]]] = []
    seen: set[str] = set()
    for number, record in enumerate(body, 1):
        if len(record) != len(names):
            raise ValueError(f"{path.name} row {number} has {len(record)} cells, not {len(names)}")
        row = dict(zip(names, (cell.strip() for cell in record), strict=True))
        label = row[key] if key else str(number)
        if label in seen:
            raise ValueError(f"{path.name} has {label!r} twice in {key!r}, so it can't be the key")
        seen.add(label)
        rows.append((label, row))
    source = path.name
    known = LOADED.get(source)
    if known and known[0] != str(path.resolve()):
        source = path.as_posix()  # two files with one name must stay distinguishable
    LOADED[source] = (str(path.resolve()), hashlib.sha256(data).hexdigest())
    name = f"{path.stem}/{sheet}" if sheet else path.stem
    return Table(name, names, rows, source, key)
