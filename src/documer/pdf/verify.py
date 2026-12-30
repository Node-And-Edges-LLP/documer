"""Comparing a finished PDF with its proof, page by page."""

from __future__ import annotations

import io
from difflib import SequenceMatcher
from itertools import zip_longest

import pypdf

from ..errors import Problem
from ..proof import compare_text


def page_texts(content: bytes) -> list[str]:
    """The text of every page, with chart labels, as a PDF reader finds it."""
    return [
        " ".join(page.extract_text().split()) for page in pypdf.PdfReader(io.BytesIO(content)).pages
    ]


def compare(content: bytes, record: dict) -> list[Problem]:
    was, now = [page["text"] for page in record["pages"]], page_texts(content)
    problems: list[Problem] = []
    for change, a, b, c, d in SequenceMatcher(None, was, now, autojunk=False).get_opcodes():
        if change == "equal":
            continue
        for old, new in zip_longest(range(a, b), range(c, d)):
            if new is None:
                fix = "It was in the original PDF."
                found = was[old][:60]
                problems.append(Problem("REMOVED", f"page {old + 1}", found, fix, "warning"))
            else:
                before = "" if old is None else was[old]
                problems += _changes(before, now[new], f"page {new + 1}")
    if not problems:
        fix = "The text is the same. Look for shapes or notes added on top, or rebuild the PDF."
        problems.append(Problem("FILE_CHANGED", "pdf", "saved again", fix, "warning"))
    return problems


def _changes(was: str, now: str, where: str) -> list[Problem]:
    """compare_text() for the parts of a page that differ, so messages stay short."""
    old, new = was.split(), now.split()
    problems = []
    for change, a, b, c, d in SequenceMatcher(None, old, new, autojunk=False).get_opcodes():
        if change != "equal":
            problems += compare_text(" ".join(old[a:b]), " ".join(new[c:d]), where)
    return problems
