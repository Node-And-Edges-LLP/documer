"""Comparing a finished Word document with its proof, paragraph by paragraph."""

from __future__ import annotations

from difflib import SequenceMatcher
from itertools import zip_longest

from ..errors import Problem
from ..pptx.verify import chart_problems
from ..proof import compare_text
from .scan import File


def _text_problems(record: dict, file: File) -> list[Problem]:
    was = [(entry["at"], entry["text"]) for entry in record["texts"]]
    now = list(file.texts())
    known = {text for _, text in was}
    problems: list[Problem] = []
    matcher = SequenceMatcher(None, [t for _, t in was], [t for _, t in now], autojunk=False)
    for change, a, b, c, d in matcher.get_opcodes():
        if change == "equal":
            continue
        for old, new in zip_longest(was[a:b], now[c:d]):
            if new is None:
                if old[1]:
                    fix = "It was in the original document."
                    problems.append(Problem("REMOVED", old[0], old[1][:60], fix, "warning"))
            elif new[0].startswith("paragraph") and new[1] in known:
                # Moved, or repeated in a table of contents. Its figures are still right.
                fix = "This text was moved or copied, but not changed."
                problems.append(Problem("TEXT_CHANGED", new[0], new[1][:60], fix, "warning"))
            else:
                problems += compare_text(old[1] if old else "", new[1], new[0])
    return problems


def _chart_changes(record: dict, file: File) -> list[Problem]:
    fix = "Rebuild the document from the data."
    left = list(record["charts"])
    changed = []
    for number, chart in enumerate(file.charts(), 1):
        where = f"chart {number}"
        same = next((e for e in left if not chart_problems(chart, where, e, fix)), None)
        if same is None:
            changed.append((where, chart))
        else:
            left.remove(same)
    problems = []
    for found, expected in zip_longest(changed, left):
        if expected is None:
            why = "It isn't in the proof, so its numbers are unknown."
            problems.append(Problem("CHART_ADDED", found[0], "chart", why, "warning"))
        elif found is None:
            why = "It was in the original document."
            problems.append(Problem("REMOVED", expected["at"], "chart", why, "warning"))
        else:
            problems += chart_problems(found[1], found[0], expected, fix)
    return problems


def compare(content: bytes, record: dict) -> list[Problem]:
    file = File(content)
    problems = _text_problems(record, file) + _chart_changes(record, file)
    if images := file.images():
        fix = "Added after saving. Numbers in it can't be read, so check it yourself."
        problems.append(
            Problem("UNVERIFIED_IMAGE", "document", f"{images} image(s)", fix, "warning")
        )
    return problems
