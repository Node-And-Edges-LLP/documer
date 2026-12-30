"""Numbers that remember which file and cell they came from, through arithmetic."""

from __future__ import annotations

from dataclasses import dataclass
from decimal import ROUND_HALF_UP, Decimal
from functools import total_ordering
from typing import Any

FORMATS = ("num", "pct", "times", "money", "usd", "usd_k", "usd_m", "usd_b")
# A format name such as "usd_m", or money() arguments such as ("€", "M")
Format = str | tuple[Any, ...]
SCALES = {"": 1, "K": 10**3, "M": 10**6, "B": 10**9}


def _round(number: Decimal, places: int) -> Decimal:
    rounded = number.quantize(Decimal(1).scaleb(-places), rounding=ROUND_HALF_UP)
    return abs(rounded) if rounded == 0 else rounded  # never show "-0%"


def money_format(fmt: tuple[Any, ...]) -> tuple[str, str, int]:
    """Check ("€", "M", 1) and fill in what was left out, the same way as money()."""
    symbol, unit, places = (*fmt, *("$", "", None)[len(fmt) :]) if len(fmt) <= 3 else (0, 0, 0)
    if not isinstance(symbol, str) or unit not in SCALES or not isinstance(places, int | None):
        raise ValueError(f'a money format looks like ("€", "M") or ("€", "", 2), not {fmt!r}')
    return symbol, unit, (1 if unit else 0) if places is None else places


def money_code(symbol: str, unit: str, places: int) -> str:
    """The Excel number format that shows a number the way money() does."""
    symbol = symbol.replace('"', "")
    decimals = _decimals(places)
    scaled = "," * list(SCALES).index(unit)
    return f'"{symbol}"#,##0{decimals}{scaled}' + (f'"{unit}"' if unit else "")


def _decimals(places: int) -> str:
    return f".{'0' * places}" if places > 0 else ""


@dataclass(frozen=True)
class Shown:
    """A value formatted for display. Pass it to a {placeholder} to keep it traceable."""

    text: str
    origin: str
    raw: str
    sources: frozenset[str]
    code: str = ""  # Excel number format, empty for text

    def __str__(self) -> str:
        return self.text

    def _no_maths(self, other: Any) -> Any:
        raise TypeError(
            f"{self.text} is already formatted, so it can't be calculated with. Do the maths "
            "first, then format the result: (a + b).usd_m()"
        )

    __add__ = __radd__ = __sub__ = __rsub__ = _no_maths
    __mul__ = __rmul__ = __truediv__ = __rtruediv__ = _no_maths


class Text(str):
    """Text read from a data file, such as a product name. Traceable like a Value."""

    origin: str
    sources: frozenset[str]

    @classmethod
    def make(cls, text: str, origin: str, sources: frozenset[str]) -> Text:
        item = cls(text)
        item.origin, item.sources = origin, sources
        return item

    def shown(self) -> Shown:
        return Shown(str(self), self.origin, str(self), self.sources)

    def __getattr__(self, name: str) -> Any:
        if name in FORMATS:
            raise AttributeError(f"{self.origin} is {str(self)!r}, which is text, not a number")
        raise AttributeError(f"text from a data file has no {name!r}")


@total_ordering
class Value:
    """A number from a data file. Do maths with it, then format it: (a / b - 1).pct()"""

    __slots__ = ("atom", "number", "origin", "sources")

    def __init__(
        self, number: Decimal, origin: str, sources: frozenset[str], atom: bool = True
    ) -> None:
        self.number, self.origin, self.sources, self.atom = number, origin, sources, atom

    def __repr__(self) -> str:
        return f"Value({self.number}, from {self.origin})"

    def __format__(self, spec: str) -> str:
        if spec:  # an f-string such as f"{growth:.1%}"
            fix = 'write "{name}" in the text and pass name=value.pct(1) to the same call'
            raise TypeError(f"{self.origin} can't be formatted with {spec!r}: {fix}")
        return repr(self)

    # Formatting

    def _shown(self, text: str, code: str) -> Shown:
        return Shown(text, self.origin, str(self.number), self.sources, code)

    def num(self, places: int = 0) -> Shown:
        return self._shown(f"{_round(self.number, places):,}", f"#,##0{_decimals(places)}")

    def pct(self, places: int = 0) -> Shown:
        """0.18 is shown as 18%."""
        text = f"{_round(self.number * 100, places):,}%"
        return self._shown(text, f"#,##0{_decimals(places)}%")

    def times(self, places: int = 1) -> Shown:
        text = f"{_round(self.number, places):,}x"
        return self._shown(text, f'#,##0{_decimals(places)}"x"')

    def money(self, symbol: str = "$", unit: str = "", places: int | None = None) -> Shown:
        """money("€", "M") shows 4820000 as €4.8M. Units: "", "K", "M", "B"."""
        if unit not in SCALES:
            raise ValueError(f"unit must be one of {list(SCALES)}, not {unit!r}")
        places = (1 if unit else 0) if places is None else places
        scaled = _round(self.number / SCALES[unit], places)
        text = f"{'-' if scaled < 0 else ''}{symbol}{abs(scaled):,}{unit}"
        return self._shown(text, money_code(symbol, unit, places))

    def formatted(self, fmt: Format) -> Shown:
        return self.money(*money_format(fmt)) if isinstance(fmt, tuple) else getattr(self, fmt)()

    def usd(self, places: int = 0) -> Shown:
        return self.money("$", "", places)

    def usd_k(self, places: int = 1) -> Shown:
        return self.money("$", "K", places)

    def usd_m(self, places: int = 1) -> Shown:
        return self.money("$", "M", places)

    def usd_b(self, places: int = 1) -> Shown:
        return self.money("$", "B", places)

    # Arithmetic

    def _combine(self, other: Any, sign: str, swap: bool = False) -> Any:
        if isinstance(other, bool) or not isinstance(other, (Value, int, float, Decimal)):
            return NotImplemented
        if not isinstance(other, Value):
            other = Value(Decimal(str(other)), str(other), frozenset())
        a, b = (other, self) if swap else (self, other)
        if sign == "/" and b.number == 0:
            raise ZeroDivisionError(f"{b.origin} is 0, so {a.origin} / {b.origin} has no value")
        number = {
            "+": lambda: a.number + b.number,
            "-": lambda: a.number - b.number,
            "*": lambda: a.number * b.number,
            "/": lambda: a.number / b.number,
        }[sign]()
        left, right = (v.origin if v.atom else f"({v.origin})" for v in (a, b))
        return Value(number, f"{left} {sign} {right}", a.sources | b.sources, atom=False)

    def __add__(self, other: Any) -> Value:
        return self._combine(other, "+")

    def __radd__(self, other: Any) -> Value:
        # sum() starts from 0; keep that zero out of the recorded origin
        return self if other == 0 else self._combine(other, "+", swap=True)

    def __sub__(self, other: Any) -> Value:
        return self._combine(other, "-")

    def __rsub__(self, other: Any) -> Value:
        return self._combine(other, "-", swap=True)

    def __mul__(self, other: Any) -> Value:
        return self._combine(other, "*")

    def __rmul__(self, other: Any) -> Value:
        return self._combine(other, "*", swap=True)

    def __truediv__(self, other: Any) -> Value:
        return self._combine(other, "/")

    def __rtruediv__(self, other: Any) -> Value:
        return self._combine(other, "/", swap=True)

    def __pow__(self, power: Any) -> Value:
        """For growth rates: (last / first) ** (1 / years) - 1"""
        if isinstance(power, bool) or not isinstance(power, (int, float, Decimal)):
            return NotImplemented
        if self.number < 0 and power != int(power):
            raise ValueError(f"{self.origin} is negative, so it has no power {power}")
        base = self.origin if self.atom else f"({self.origin})"
        number = self.number ** Decimal(str(power))
        return Value(number, f"{base} ** {power:.6g}", self.sources, atom=False)

    def __neg__(self) -> Value:
        return Value(-self.number, f"-({self.origin})", self.sources)

    def __abs__(self) -> Value:
        return Value(abs(self.number), f"abs({self.origin})", self.sources)

    def __float__(self) -> float:
        return float(self.number)

    def _plain(self, other: Any) -> Decimal | None:
        if isinstance(other, Value):
            return other.number
        return Decimal(str(other)) if isinstance(other, (int, float, Decimal)) else None

    def __eq__(self, other: object) -> bool:
        plain = self._plain(other)
        return plain is not None and self.number == plain

    def __lt__(self, other: Any) -> bool:
        plain = self._plain(other)
        return NotImplemented if plain is None else self.number < plain

    def __hash__(self) -> int:
        return hash(self.number)
