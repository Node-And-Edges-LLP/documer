"""Finding numbers in text that did not come from data.

Errors block saving. Small bare integers ("3 regions") are only warnings, because they
are usually prose, but they are still reported since a count can be wrong.
"""

from __future__ import annotations

import re
from collections.abc import Iterable
from dataclasses import dataclass

_UNIT = r"(?:\s?(?:%|percent\b|per\s?cent\b|million\b|billion\b|trillion\b|thousand\b|bps\b)"
_UNIT += r"|(?:K|M|B|bn|mn|x|k|m)\b)"
_DIGITS = re.compile(
    rf"(?<![\w.,/])(?P<sign>[+\-\u2212]?)(?P<cur>[$€£₹¥]\s?)?"
    rf"(?P<num>\d+(?:,\d+)*(?:\.\d+)?|\.\d+)(?P<unit>{_UNIT})?(?![\w/]|[.,]\d)"
)
_WORDS = (
    "one two three four five six seven eight nine ten eleven twelve thirteen fourteen fifteen "
    "sixteen seventeen eighteen nineteen twenty thirty forty fifty sixty seventy eighty ninety "
    "hundred"
).split()
_SPELLED = re.compile(
    rf"\b(?:{'|'.join(_WORDS)})(?:[\s-](?:{'|'.join(_WORDS)}))*"
    r"[\s-](?:percent|per cent|million|billion|trillion|thousand)\b",
    re.I,
)
_MONTH = (
    r"(?:jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|june?|july?|aug(?:ust)?"
    r"|sept?(?:ember)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)\b\.?"
)
_LABELS = (
    "phase step stage part section slide page chapter figure fig table appendix item level tier "
    "version v week day month quarter year sprint milestone option priority top no number wave"
)
# Digits that name something or give a date rather than state a quantity.
_HARMLESS = re.compile(
    rf"\b(?:{'|'.join(_LABELS.split())})\.?\s#?\d+(?:\.\d+)*(?:\s?(?:-|–|to|and|&)\s?\d+)?\b"
    rf"(?!\s?%|\s?percent)"
    rf"|\b\d{{1,2}}(?:st|nd|rd|th)?\s{_MONTH}(?:\s\d{{4}})?"
    rf"|\b{_MONTH}\s\d{{1,2}}(?:st|nd|rd|th)?\b(?!\s?%|\s?percent)(?:,?\s\d{{4}})?"
    r"|\b\d{1,2}:\d\d\b"  # clock times
    r"|\b\d{4}-\d\d(?:-\d\d)?\b|\b\d{1,2}/\d{1,2}/\d{2,4}\b|\b24/7\b"
    r"|\b(?:ISO|SOC|IFRS|IAS|ASC|RFC|GAAP|HTTP)(?:/IEC)?[\s-]\d+(?::\d{4})?\b"
    r"|\b[A-Za-z]+-\d+(?:\.\d+)*\b"  # GPT-5, COVID-19
    r"|^\s*\d{1,2}[.)]\s",
    re.I | re.M,
)
_YEAR = re.compile(r"(?:19|20)\d\d")


@dataclass(frozen=True)
class Hit:
    start: int
    end: int
    text: str
    level: str


def _covered(start: int, end: int, spans: Iterable[tuple[int, int]]) -> bool:
    return any(a <= start and end <= b for a, b in spans)


def allowed_spans(text: str, allowed: Iterable[str]) -> list[tuple[int, int]]:
    """Where allowed phrases occur whole, so allow("25%") does not permit "125%"."""
    return [
        match.span()
        for phrase in allowed
        for match in re.finditer(rf"(?<![\w.,$€£₹¥]){re.escape(phrase)}(?![\w%])", text)
    ]


def unbound(
    text: str, bound: Iterable[tuple[int, int]] = (), allowed: Iterable[str] = ()
) -> list[Hit]:
    """Numbers in text outside the bound spans and allowed phrases."""
    skip = [*bound, *allowed_spans(text, allowed)]
    harmless = [match.span() for match in _HARMLESS.finditer(text)]
    hits = []
    for match in _DIGITS.finditer(text):
        # A sign or currency typed next to a bound value is part of that value's text.
        if _covered(match.start("num"), match.end("num"), skip):
            continue
        plain = not (match["cur"] or match["unit"])
        if plain and (
            _covered(match.start("num"), match.end("num"), harmless)
            or _YEAR.fullmatch(match["num"])
        ):
            continue
        whole = match["num"].isdigit() and match["sign"] in ("", "-")
        level = "warning" if plain and whole and int(match["num"]) <= 10 else "error"
        hits.append(Hit(match.start(), match.end(), match[0].strip(), level))
    for match in _SPELLED.finditer(text):
        if not _covered(*match.span(), skip):
            hits.append(Hit(*match.span(), match[0], "error"))
    return sorted(hits, key=lambda hit: hit.start)


def every_number(text: str) -> Iterable[re.Match[str]]:
    """All numbers, including years and names, for comparing two versions of a text."""
    yield from re.finditer(rf"[+\-\u2212]?[$€£₹¥]?\d+(?:[,.]\d+)*(?:{_UNIT})?", text)
    yield from _SPELLED.finditer(text)
