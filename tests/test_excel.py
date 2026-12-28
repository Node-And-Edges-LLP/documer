import datetime
from pathlib import Path

import openpyxl
import pytest

from documer import load

BUDGET = Path(__file__).parent.parent / "examples/budget.xlsx"


def book(path, rows, **sheets):
    workbook = openpyxl.Workbook()
    for row in rows:
        workbook.active.append(row)
    for name in sheets:
        workbook.create_sheet(name)
    workbook.save(path)
    return path


def test_formulas_use_saved_results_and_header_can_move():
    table = load(BUDGET, key="Team", sheet="Budget", header=3)
    assert table.columns == ["Team", "Budget", "Actual", "Used"]
    assert table["Sales", "Used"].pct().text == "106%"
    assert table["Sales", "Used"].origin == "budget/Budget[Sales].Used"


def test_cell_types(tmp_path):
    rows = [["k", "v"], ["float", 4820000.0], ["tiny", 0.0000001], ["yes", True], ["text", "007"],
            [2026, 0.1], ["day", datetime.date(2026, 3, 1)]]  # fmt: skip
    table = load(book(tmp_path / "b.xlsx", rows), key="k")
    assert str(table["float", "v"].number) == "4820000"
    assert table["tiny", "v"].origin == "b[tiny].v" and table["tiny", "v"] == 0.0000001
    assert table["day", "v"] == "2026-03-01" and table["yes", "v"] == "TRUE"
    assert table["text", "v"] == "007" and table[2026, "v"] == 0.1


def test_problems_are_explained(tmp_path):
    with pytest.raises(ValueError, match="several sheets"):
        load(book(tmp_path / "a.xlsx", [["k"], ["x"]], Other=1))
    with pytest.raises(ValueError, match="A2 is a formula with no saved result"):
        load(book(tmp_path / "f.xlsx", [["k"], ["=1+1"]]))
    with pytest.raises(ValueError, match="header="):
        load(book(tmp_path / "t.xlsx", [["Title"], ["k", "v"], ["x", 1]]))
    with pytest.raises(KeyError, match="Budget"):
        load(BUDGET, sheet="Nope")


def test_empty_columns_and_rows_are_ignored(tmp_path):
    rows = [["k", None, "v"], [None, None, None], ["x", None, 1]]
    assert load(book(tmp_path / "e.xlsx", rows)).columns == ["k", "v"]
