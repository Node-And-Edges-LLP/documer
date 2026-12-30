"""Comparing a finished workbook with its proof, cell by cell."""

from __future__ import annotations

import io
import math
from typing import Any

import openpyxl

from ..errors import Problem
from ..proof import compare_text
from . import scan


def _code(number_format: str) -> str:
    """Excel rewrites formats when it saves: "M" may become \\M."""
    return number_format.replace('"', "").replace("\\", "")


def _cell_problems(where: str, cell: Any, was: dict | None) -> list[Problem]:
    now, before = cell.value, was["value"] if was else ""
    fix = "Not from the data. Restore it, or rebuild the workbook."
    if cell.data_type == "f":
        if now == before:
            return []
        return [Problem("NUMBER_CHANGED", where, f"{before} became {now}", fix)]
    if not scan.is_number(cell) or not isinstance(before, (int, float)):
        if scan.is_number(cell):
            found = f"{before or 'none'} became {now}"
            return [Problem("NUMBER_CHANGED", where, found, fix)]
        return compare_text(str(before), str(now), where)
    if not math.isclose(now, before, rel_tol=1e-12):
        return [Problem("NUMBER_CHANGED", where, f"{before} became {now}", fix)]
    shown = was["format"] if was else ""
    if _code(cell.number_format) != _code(shown):
        found, fix = f"format {shown} became {cell.number_format}", "Check how it is shown now."
        return [Problem("TEXT_CHANGED", where, found, fix, "warning")]
    return []


def compare(content: bytes, record: dict) -> list[Problem]:
    book = openpyxl.load_workbook(io.BytesIO(content))
    recorded = {entry["cell"]: entry for entry in record["cells"]}
    problems: list[Problem] = []
    for where, cell in scan.cells(book):
        problems += _cell_problems(where, cell, recorded.pop(where, None))
    gone: dict[str, list[dict]] = {}
    for where, entry in recorded.items():
        gone.setdefault(where.rpartition("!")[0], []).append(entry)
    for sheet, entries in gone.items():
        fix = "It was in the original workbook."
        if sheet not in book.sheetnames:
            problems.append(Problem("REMOVED", f"sheet {sheet}", "whole sheet", fix, "warning"))
            continue
        for entry in entries:
            found = str(entry["value"])[:60]
            problems.append(Problem("REMOVED", entry["cell"], found, fix, "warning"))
    was = [(chart["sheet"], tuple(chart["draws"])) for chart in record["charts"]]
    for sheet_ in book.worksheets:
        for chart in sheet_._charts:  # type: ignore[attr-defined]
            drawn = (sheet_.title, tuple(scan.chart_refs(chart)))
            if drawn in was:
                was.remove(drawn)
                continue
            fix = "It doesn't draw the cells it did when saved, or is new. Check it."
            problems.append(Problem("CHART_CHANGED", f"sheet {sheet_.title}", "chart", fix))
    for sheet, _ in was:
        if sheet in book.sheetnames:
            fix = "It was in the original workbook."
            problems.append(Problem("REMOVED", f"sheet {sheet}", "chart", fix, "warning"))
    return problems
