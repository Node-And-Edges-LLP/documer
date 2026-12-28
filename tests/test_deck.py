import json
import time

import pytest
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches

from documer import Deck, DocumerError

BOX = (Inches(1), Inches(2), Inches(4), Inches(1))


def codes(deck, level="error"):
    return [(p.code, p.found) for p in deck.check() if p.level == level]


def full(pnl):
    q3, q2 = pnl["2026Q3", "revenue"], pnl["2026Q2", "revenue"]
    deck = Deck()
    deck.title("Q3 review")
    deck.kpi(
        "Up {g}", {"Revenue": (q3.usd_m(), "was {old}")}, g=(q3 / q2 - 1).pct(), old=q2.usd_m()
    )
    deck.chart("Trend", pnl, x="quarter", y=["revenue", "cost"], fmt="usd_m", caption="By quarter")
    with deck.custom() as slide:
        shape = slide.pptx.shapes.add_shape(MSO_SHAPE.OVAL, *BOX)
        slide.write(shape, "{rev}", rev=q3.usd_m())
    return deck


def test_full_deck(pnl, tmp_path):
    saved = full(pnl).save(tmp_path / "d.pptx")
    assert saved.warnings == []
    slides = Presentation(saved.path).slides
    assert [s.shapes.title.text for s in list(slides)[:3]] == ["Q3 review", "Up 18%", "Trend"]
    chart = next(s for s in slides[2].shapes if s.has_chart).chart
    assert list(chart.series[0].values) == [4085000, 4820000]
    proof = json.loads(saved.proof.read_text(encoding="utf-8"))
    assert [f["shown"] for f in proof["figures"]] == ["18%", "$4.8M", "$4.1M", "$4.8M"]
    assert proof["charts"][0]["series"]["cost"][1] == {
        "value": "2700000", "from": "pnl[2026Q3].cost"}  # fmt: skip
    assert proof["sources"][0]["file"] == "pnl.csv"


def test_same_input_gives_the_same_file(pnl, tmp_path):
    full(pnl).save(tmp_path / "a.pptx")
    time.sleep(2.1)  # zip and workbook timestamps have a resolution of up to two seconds
    full(pnl).save(tmp_path / "b.pptx")
    assert (tmp_path / "a.pptx").read_bytes() == (tmp_path / "b.pptx").read_bytes()


def test_typed_number_blocks_saving_and_writes_nothing(pnl, tmp_path):
    deck = Deck()
    deck.title("Revenue grew 25%")
    with pytest.raises(DocumerError, match='slide 1.*"25%"'):
        deck.save(tmp_path / "d.pptx")
    assert not list(tmp_path.glob("d.*"))


def test_f_string_is_caught(pnl):
    deck = Deck()
    deck.title(f"Revenue is {pnl['2026Q3', 'revenue'].usd_m()}")
    assert codes(deck) == [("UNBOUND_NUMBER", "$4.8M")]


def test_every_problem_is_reported_at_once(pnl):
    deck = Deck()
    deck.title("Up {g} and {x}", g=pnl["2026Q3", "revenue"], unused=1)
    deck.title("word " * 200)
    assert {c for c, _ in codes(deck)} == {
        "UNFORMATTED_VALUE",
        "MISSING_VALUE",
        "UNUSED_VALUE",
        "UNBOUND_NUMBER",
        "TEXT_OVERFLOW",
    }


def test_raw_shapes_are_scanned(pnl):
    deck = Deck()
    slide = deck.custom().pptx
    slide.shapes.add_textbox(*BOX).text_frame.text = "Margin 41%"
    group = slide.shapes.add_group_shape()
    group.shapes.add_textbox(*BOX).text_frame.text = "Grouped $9.9M"
    slide.shapes.add_table(1, 1, *BOX).table.cell(0, 0).text = "1,250"
    slide.notes_slide.notes_text_frame.text = "Mention 77%"
    data = CategoryChartData()
    data.categories = ["a"]
    data.add_series("s", (7,))
    slide.shapes.add_chart(XL_CHART_TYPE.PIE, *BOX, data)
    assert [found for _, found in codes(deck)] == ["41%", "$9.9M", "1,250", "77%"]
    assert codes(deck, "warning") == [("UNVERIFIED_CHART", "chart")]


def test_overwriting_bound_text_is_caught(pnl):
    deck = Deck()
    slide = deck.custom()
    shape = slide.pptx.shapes.add_textbox(*BOX)
    slide.write(shape, "Rev {r}", r=pnl["2026Q3", "revenue"].usd_m())
    assert codes(deck) == []
    shape.text_frame.text = "Rev $5.8M"
    assert codes(deck) == [("UNBOUND_NUMBER", "$5.8M")]


def test_chart_from_computed_values(pnl):
    deck = Deck()
    totals = {r: pnl.filter(region=r).sum("revenue") for r in pnl.unique("region")}
    deck.chart("By region", totals, kind="bar", fmt="usd_m")
    assert codes(deck) == []
    deck.chart("Typed", {"EU": 5, "US": totals["US"]})
    assert codes(deck) == [("UNBOUND_NUMBER", "Value/EU: 5")]


def test_allow_is_recorded(pnl, tmp_path):
    deck = Deck()
    deck.title("Serving 250 markets")
    deck.allow("250 markets", reason="company fact")
    proof = json.loads(deck.save(tmp_path / "d.pptx").proof.read_text(encoding="utf-8"))
    assert proof["allowed"] == [{"text": "250 markets", "reason": "company fact"}]


def test_no_data_means_warnings_only(tmp_path):
    deck = Deck()
    deck.title("Grew 25%")
    assert len(deck.save(tmp_path / "d.pptx").warnings) == 1


def test_labels_from_data_may_contain_numbers(tmp_path):
    from documer import load

    (tmp_path / "p.csv").write_text("name,sales\nModel 5000 XL,12\n")
    table = load(tmp_path / "p.csv")
    deck = Deck()
    deck.title("Best: {p}", p=table["1", "name"])
    deck.chart("Sales", table, x="name", y="sales")
    deck.chart("Again", {table["1", "name"]: table["1", "sales"]})
    assert codes(deck) == []


@pytest.mark.parametrize("kind", ["column", "bar", "line"])
def test_chart_kinds_and_gaps(tmp_path, kind):
    from documer import load

    (tmp_path / "p.csv").write_text("k,v\na,1\nb,\nc,-3\n")
    deck = Deck()
    deck.chart("T", load(tmp_path / "p.csv", key="k"), x="k", y="v", kind=kind)
    saved = deck.save(tmp_path / "d.pptx")
    assert saved.figures == 2
    chart = Presentation(saved.path).slides[0].shapes[1].chart
    assert list(chart.series[0].values) == [1, None, -3]


def test_bad_arguments(pnl):
    deck = Deck()
    with pytest.raises(ValueError, match="kind"):
        deck.chart("T", pnl, x="quarter", y="revenue", kind="pie")
    with pytest.raises(ValueError, match="1 to 4"):
        deck.kpi("T", {str(i): "x" for i in range(5)})
    with pytest.raises(KeyError, match="Columns"):
        deck.chart("T", pnl, x="nope", y="revenue")
    with pytest.raises(ValueError, match="not a number"):
        deck.chart("T", pnl, x="quarter", y="region")
