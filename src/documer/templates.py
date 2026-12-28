"""Filling {placeholders} while remembering which characters came from data."""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from typing import Any

from .errors import Problem
from .values import Shown, Text, Value

_PLACEHOLDER = re.compile(r"\{(\w+)\}")
_NOT_A_NAME = re.compile(r"\{\s*[A-Za-z_][^{}\n]*\}")  # {q3.usd_m()}, {growth:.1f}


@dataclass
class Rendered:
    text: str
    spans: list[tuple[int, int, Shown]] = field(default_factory=list)


def as_shown(item: Any) -> Shown | None:
    if isinstance(item, Shown):
        return item
    if isinstance(item, Text):
        return item.shown()
    return None


def render(
    template: Any, values: dict[str, Any], where: str, problems: list[Problem], used: set[str]
) -> Rendered:
    """Fill a template. A formatted value may also be given instead of a template."""
    out = Rendered("")

    def add(item: Any, name: str) -> None:
        shown = as_shown(item)
        if shown:
            out.spans.append((len(out.text), len(out.text) + len(shown.text), shown))
            out.text += shown.text
            return
        if isinstance(item, Value):
            fix = f"Format it, for example {name}.num(), {name}.pct() or {name}.usd_m()."
            problems.append(Problem("UNFORMATTED_VALUE", where, name, fix))
        out.text += str(item.number if isinstance(item, Value) else item)

    if not isinstance(template, str) or isinstance(template, Text):
        add(template, "value")
        return out
    position = 0
    for match in _PLACEHOLDER.finditer(template):
        out.text += template[position : match.start()]
        position = match.end()
        name = match[1]
        if name in values:
            used.add(name)
            add(values[name], name)
        else:
            fix = f"Pass {name}=... to the same call."
            problems.append(Problem("MISSING_VALUE", where, match[0], fix))
            out.text += "?"
    out.text += template[position:]
    for wrong in _NOT_A_NAME.findall(_PLACEHOLDER.sub("", template)):
        fix = "Write {name} and pass name=value.pct() or another format to the same call."
        problems.append(Problem("BAD_PLACEHOLDER", where, wrong, fix))
    return out
