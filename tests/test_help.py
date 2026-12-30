"""Help pages are part of the interface: agents copy from them, and errors point to them."""

import re
import subprocess
import sys
from pathlib import Path

import pytest

from documer import guide
from documer.cli import main

SOURCE = Path(guide.__file__).parent


@pytest.mark.parametrize("topic", [topic for topic in guide.TOPICS if topic != "errors"])
def test_examples_run(topic, tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    (tmp_path / "sales.csv").write_text(
        "quarter,region,revenue,cost\n2026Q2,EU,4085000,2450000\n2026Q3,US,4820000,2700000\n"
    )
    scope: dict = {}
    for example in re.findall(r"```python\n(.*?)```", guide.read(topic), re.S):
        exec(example, scope)
        for name in {"deck", "pdf", "doc", "book"} & scope.keys():
            assert scope[name].check() == []


def test_the_format_table_is_true():
    from decimal import Decimal

    from documer import Value

    big, small = (Value(Decimal(n), "x", frozenset()) for n in ("4820000", "0.183"))
    shown = [big.num(), big.num(1), big.usd(), big.usd_k(), big.usd_m(), big.usd_b()]
    shown += [big.money("€", "M", 2), small.pct(), small.pct(1), small.times()]
    page = guide.read("numbers")
    assert [str(item) for item in shown if str(item) not in page] == []


def test_every_code_is_explained_and_no_more():
    used = set()
    for file in SOURCE.rglob("*.py"):
        used |= set(re.findall(r'"([A-Z]+_[A-Z]+)"', file.read_text(encoding="utf-8")))
    assert used == set(guide.codes())


def test_pages_stay_short():
    assert {t for t in guide.TOPICS if len(guide.read(t)) > 4000} == set()


def test_command(capsys):
    assert main(["help"]) == 0
    listed = capsys.readouterr().out
    assert all(topic in listed for topic in guide.TOPICS)
    assert main(["help", "layouts"]) == 0
    assert "s.row(" in capsys.readouterr().out
    assert main(["help", "text_overflow"]) == 0
    assert "Shorten it" in capsys.readouterr().out
    assert main(["help", "layout"]) == 2
    assert "Did you mean layouts?" in capsys.readouterr().err


def test_runs_as_a_module():
    command = [sys.executable, "-m", "documer", "help"]
    assert "slides" in subprocess.run(command, capture_output=True, text=True, check=True).stdout
