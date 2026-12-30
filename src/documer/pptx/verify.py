"""Comparing a finished deck with its proof, to find edits made after saving."""

from __future__ import annotations

import io
import math
from typing import Any

import pptx

from ..errors import Problem
from ..proof import compare_text
from .scan import scan


def _chart_problems(item: Any, expected: dict) -> list[Problem]:
    series = {s.name: list(s.values) for s in item.chart.plots[0].series}
    recorded = {
        name: [None if v is None else float(v["value"]) for v in column]
        for name, column in expected["series"].items()
    }
    fix = "Rebuild the deck from the data."
    if series.keys() != recorded.keys() or any(
        len(series[name]) != len(column) for name, column in recorded.items()
    ):
        return [Problem("CHART_CHANGED", item.where, "different series or points", fix)]
    problems = []
    if list(item.chart.plots[0].categories) != expected["categories"]:
        problems.append(Problem("CHART_CHANGED", item.where, "different labels", fix))
    for name, column in recorded.items():
        points = zip(expected["categories"], column, series[name], strict=True)
        for label, was, now in points:
            same = was is now if was is None or now is None else math.isclose(was, now)
            if not same:
                found = f"{name}/{label}: {was} became {now}"
                problems.append(Problem("CHART_CHANGED", item.where, found, fix))
    return problems


def compare(content: bytes, record: dict) -> list[Problem]:
    problems: list[Problem] = []
    texts = {(t["page"], t["shape"], t["cell"]): t for t in record["texts"]}
    plotted = {(c["page"], c["shape"]): c for c in record["charts"]}
    for item in scan(pptx.Presentation(io.BytesIO(content))):
        if item.kind == "text":
            known = texts.pop(item.key, None)
            problems += compare_text(known["text"] if known else "", item.text, item.where)
        elif item.kind == "chart":
            expected = plotted.pop((item.page, item.shape_id), None)
            if expected:
                problems += _chart_problems(item, expected)
            else:
                fix = "It isn't in the proof, so its numbers are unknown."
                problems.append(Problem("CHART_ADDED", item.where, "chart", fix, "warning"))
    for entry in [*texts.values(), *plotted.values()]:
        found = entry.get("text", "chart")[:60]
        fix = "It was in the original deck."
        problems.append(Problem("REMOVED", f"slide {entry['slide']}", found, fix, "warning"))
    return problems
