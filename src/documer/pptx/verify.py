"""Comparing a finished deck with its proof file, to find edits made after saving."""

from __future__ import annotations

import hashlib
import json
import math
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import pptx

from .. import check
from ..errors import Problem
from .package import content_hash
from .scan import scan


@dataclass(frozen=True)
class Report:
    path: Path
    figures: int
    problems: list[Problem]

    @property
    def ok(self) -> bool:
        """True when no figure and no source file changed. Reworded text only warns."""
        return all(problem.level != "error" for problem in self.problems)

    def __str__(self) -> str:
        head = "OK" if self.ok else "CHANGED"
        lines = [f"{head}: {self.path.name}, {self.figures} figures on record"]
        return "\n".join([*lines, *(f"  {problem}" for problem in self.problems)])


def _numbers(text: str) -> list[str]:
    """In order, so that swapping two figures counts as a change."""
    return [match[0].strip() for match in check.every_number(text)]


def _source_problems(proof: dict, folders: list[Path]) -> list[Problem]:
    problems = []
    for source in proof["sources"]:
        file = next((f / source["file"] for f in folders if (f / source["file"]).is_file()), None)
        if file is None:
            fix = "Pass the folder that holds it to check it too."
            problems.append(Problem("SOURCE_MISSING", "data", source["file"], fix, "warning"))
        elif hashlib.sha256(file.read_bytes()).hexdigest() != source["sha256"]:
            fix = "The data changed after the deck was made. Rebuild the deck."
            problems.append(Problem("SOURCE_CHANGED", "data", source["file"], fix))
    return problems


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


def verify(path: str | Path, data: str | Path | None = None) -> Report:
    """Check a saved deck against its .proof.json. data is the folder of source files."""
    path = Path(path)
    proof_path = path.with_suffix(".proof.json")
    if not proof_path.is_file():
        raise FileNotFoundError(f"{proof_path.name} is missing, so {path.name} can't be checked")
    proof = json.loads(proof_path.read_text(encoding="utf-8"))
    if proof.get("proof_version") != 1:
        raise ValueError(f"{proof_path.name} was made by a different version of Documer")
    figures = len(proof["figures"]) + sum(
        value is not None
        for chart in proof["charts"]
        for column in chart["series"].values()
        for value in column
    )
    folders = [Path(data)] if data is not None else [path.parent, Path.cwd()]
    problems = _source_problems(proof, folders)
    content = path.read_bytes()
    if content_hash(content) == proof["content_sha256"]:
        return Report(path, figures, problems)

    texts = {(t["page"], t["shape"], t["cell"]): t for t in proof["texts"]}
    plotted = {(c["page"], c["shape"]): c for c in proof["charts"]}
    for item in scan(pptx.Presentation(str(path))):
        if item.kind == "text":
            known = texts.pop(item.key, None)
            was = known["text"] if known else ""
            if item.text == was:
                continue
            before, after = _numbers(was), _numbers(item.text)
            if before != after:
                found = f"{', '.join(before) or 'none'} became {', '.join(after) or 'none'}"
                fix = "Not from the data. Restore it, or rebuild the deck."
                problems.append(Problem("NUMBER_CHANGED", item.where, found, fix))
            else:
                fix = "The numbers are the same, but read it again."
                found = item.text[:60]
                problems.append(Problem("TEXT_CHANGED", item.where, found, fix, "warning"))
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
    return Report(path, figures, problems)
