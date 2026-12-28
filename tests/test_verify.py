import json

import pytest
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.util import Inches

from documer import Deck, verify
from documer.cli import main


@pytest.fixture
def saved(pnl, csv_file):
    q3 = pnl["2026Q3", "revenue"]
    deck = Deck()
    deck.kpi("Revenue up to {r}, from {o}", {"Revenue": q3.usd_m()}, notes="Say {r}",
             r=q3.usd_m(), o=pnl["2026Q2", "revenue"].usd_m())  # fmt: skip
    deck.chart("Trend", pnl, x="quarter", y="revenue")
    deck.table("Detail", pnl)
    return deck.save(csv_file.parent / "d.pptx").path


def edit(path, change):
    deck = Presentation(path)
    change(deck)
    deck.save(path)


def codes(path, **kw):
    return [(p.code, p.level) for p in verify(path, **kw).problems]


def runs(shape):
    return shape.text_frame.paragraphs[0].runs


def retitle(path, text):
    edit(path, lambda deck: setattr(runs(deck.slides[0].shapes.title)[0], "text", text))


def test_untouched(saved):
    assert verify(saved).ok and codes(saved) == []


def test_resaving_without_changes_is_fine(saved):
    edit(saved, lambda deck: None)
    assert codes(saved) == []


def test_edited_number(saved):
    retitle(saved, "Revenue up to $5.8M, from $4.1M")
    report = verify(saved)
    assert not report.ok
    assert "$4.8M, $4.1M became $5.8M, $4.1M" in str(report)


def test_swapped_numbers(saved):
    retitle(saved, "Revenue up to $4.1M, from $4.8M")
    assert codes(saved) == [("NUMBER_CHANGED", "error")]


def test_reworded_text_only_warns(saved):
    retitle(saved, "Revenue down to $4.8M, from $4.1M")
    assert codes(saved) == [("TEXT_CHANGED", "warning")]
    assert verify(saved).ok


def test_table_notes_and_added_text(saved):
    def change(deck):
        table = next(s for s in deck.slides[2].shapes if s.has_table).table
        runs(table.cell(1, 1))[0].text = "9"
        runs(deck.slides[0].notes_slide.notes_placeholder)[0].text = "Say $9M"
        box = deck.slides[0].shapes.add_textbox(0, 0, Inches(1), Inches(1))
        box.text_frame.text = "Up 40%"

    edit(saved, change)
    assert codes(saved) == [("NUMBER_CHANGED", "error")] * 3


def test_edited_chart(saved):
    def change(deck):
        chart = next(s for s in deck.slides[1].shapes if s.has_chart).chart
        data = CategoryChartData()
        data.categories = ["2026Q2", "2026Q3"]
        data.add_series("revenue", (4085000, 9999999))
        chart.replace_data(data)

    edit(saved, change)
    assert codes(saved) == [("CHART_CHANGED", "error")]


def test_reordered_slides_are_recognised(saved):
    def change(deck):
        order = deck.slides._sldIdLst
        order.insert(0, order[2])

    edit(saved, change)
    assert codes(saved) == []


def test_removed_slide(saved):
    def change(deck):
        deck.slides._sldIdLst.remove(deck.slides._sldIdLst[2])

    edit(saved, change)
    assert set(codes(saved)) == {("REMOVED", "warning")}


def test_source_files(saved, csv_file, tmp_path_factory, monkeypatch):
    elsewhere = tmp_path_factory.mktemp("other")
    assert codes(saved, data=elsewhere) == [("SOURCE_MISSING", "warning")]
    csv_file.write_text(csv_file.read_text() + "2026Q4,1,1,EU\n")
    assert codes(saved) == [("SOURCE_CHANGED", "error")]


def test_command_line(saved, capsys):
    assert main(["verify", str(saved)]) == 0
    assert "OK: d.pptx" in capsys.readouterr().out
    retitle(saved, "$9M")
    assert main(["verify", str(saved), "--json"]) == 1
    assert json.loads(capsys.readouterr().out)["ok"] is False
    saved.with_suffix(".proof.json").unlink()
    assert main(["verify", str(saved)]) == 2
    assert "missing" in capsys.readouterr().err
