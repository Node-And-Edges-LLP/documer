"""Mistakes agents make, and the message that lets them fix each one in a single rerun."""

import pytest

from documer import Deck, DocumerError, load


@pytest.mark.parametrize("text", ["Up {q3.usd_m()}", "Up {growth:.1f}", "Up { growth }"])
def test_code_inside_braces(pnl, text):
    deck = Deck()
    deck.bullets("Growth", [text])
    with pytest.raises(DocumerError, match="BAD_PLACEHOLDER.*Write {name} and pass"):
        deck.save("never.pptx")


def test_other_braces_are_left_alone():
    deck = Deck()
    deck.bullets("Sets", ["{ } and {1, 2}"])
    assert not [p for p in deck.check() if p.code == "BAD_PLACEHOLDER"]


def test_f_string_with_a_format(pnl):
    with pytest.raises(TypeError, match=r"pass name=value\.pct\(1\)"):
        f"{pnl['2026Q3', 'revenue']:,.0f}"


def test_formatting_text(pnl):
    with pytest.raises(AttributeError, match="is 'US', which is text, not a number"):
        pnl["2026Q3", "region"].usd_m()


def test_keys_are_data_too(tmp_path):
    file = tmp_path / "customers.csv"
    file.write_text("id,sales\n4501,10\n4502,20\n")
    t = load(file, key="id")
    deck = Deck()
    best = max(t.keys, key=lambda k: t[k, "sales"])
    deck.chart("Best: {best}", {k: t[k, "sales"] for k in t.keys}, best=best)
    assert deck.check() == []


def test_growth_rate(pnl):
    rate = (pnl["2026Q3", "revenue"] / pnl["2026Q2", "revenue"]) ** (1 / 2) - 1
    assert str(rate.pct(1)) == "8.6%"
    assert "** 0.5) - 1" in rate.origin
    with pytest.raises(ValueError, match="negative"):
        (-pnl["2026Q3", "revenue"]) ** 0.5


def test_errors_point_to_help(pnl):
    deck = Deck()
    deck.title("Up 25%")
    with pytest.raises(DocumerError, match="python -m documer help UNBOUND_NUMBER"):
        deck.save("never.pptx")


def test_header_on_the_wrong_row(tmp_path):
    file = tmp_path / "waits.csv"
    file.write_text("Waiting times,\nBy clinic,\nClinic,Wait\nA,10\n")
    with pytest.raises(ValueError, match=r"Is it header=3\? That row is \['Clinic', 'Wait'\]"):
        load(file)


def test_other_currencies(pnl):
    deck = Deck()
    deck.chart("Revenue", pnl, x="quarter", y="revenue", fmt=("€", "M"))
    deck.table("Revenue", pnl, columns=["quarter", "revenue"], fmt={"revenue": ("€", "M", 2)})
    labels = deck.pptx.slides[0].shapes[1].chart.plots[0].data_labels
    assert labels.number_format == '"€"#,##0.0,,"M"'
    assert deck.pptx.slides[1].shapes[1].table.cell(2, 1).text == "€4.82M"
    assert deck.check() == []
    for wrong in (("€", "X"), ("€", "M", "2"), ("€", "M", 1, 1), "eur"):
        with pytest.raises(ValueError, match='"€", "M"'):
            deck.chart("Revenue", pnl, x="quarter", y="revenue", fmt=wrong)


def test_text_added_after_write(pnl):
    deck = Deck()
    with deck.custom("Revenue") as s:
        box = s.pptx.shapes.add_textbox(0, 2_000_000, 5_000_000, 900_000)
        s.write(box, "{r}", r=pnl["2026Q3", "revenue"].usd_m())
        box.text_frame.paragraphs[0].add_run().text = " in total"
    with pytest.raises(DocumerError, match="changed after write"):
        deck.save("never.pptx")


def test_kpi_slide_and_kpi_block_mixed_up(pnl):
    deck = Deck()
    revenue = pnl.sum("revenue").usd_m()
    with pytest.raises(TypeError, match=r"takes its cards as a dict.*use s\.kpi"):
        deck.kpi("Total revenue", revenue)
    with pytest.raises(TypeError, match=r"made with s\.text.*not NoneType"):
        with deck.slide("Results") as s:
            s.row(deck.kpi("Total", {"Revenue": revenue}))


def test_styling_that_does_not_exist():
    deck = Deck()
    with deck.slide("Results") as s:
        s.row(s.text("Hello", size=44))
    assert "There is no size= here" in deck.check()[0].fix


def test_column_without_a_row(pnl):
    with pytest.raises(KeyError, match=r'\.sum\("revenue"\)'):
        pnl["revenue"]


def test_maths_after_formatting(pnl):
    q2, q3 = pnl["2026Q2", "revenue"], pnl["2026Q3", "revenue"]
    for wrong in (lambda: q3.usd_m() + q2.usd_m(), lambda: sum([q3.num()]), lambda: q3 / q2.num()):
        with pytest.raises(TypeError, match="Do the maths first, then format"):
            wrong()
