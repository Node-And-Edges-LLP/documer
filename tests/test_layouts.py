import re

import pytest
from pptx import Presentation

from documer import Deck, load
from documer.themes import THEMES


def codes(deck):
    return [p.code for p in deck.check() if p.level == "error"]


def luminance(colour):
    parts = [int(colour[i : i + 2], 16) / 255 for i in (0, 2, 4)]
    r, g, b = (p / 12.92 if p <= 0.04045 else ((p + 0.055) / 1.055) ** 2.4 for p in parts)
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


def contrast(a, b):
    high, low = sorted((luminance(a), luminance(b)), reverse=True)
    return (high + 0.05) / (low + 0.05)


@pytest.mark.parametrize("theme", THEMES.values(), ids=lambda t: t.name)
def test_colours_are_readable(theme):
    for text in (theme.ink, theme.muted, theme.accent):
        for behind in (theme.paper, theme.surface):
            assert contrast(text, behind) >= 4.5, (text, behind)
    assert contrast("FFFFFF", theme.band) >= 4.5
    for colour in theme.series:
        assert contrast(colour, theme.paper) >= 2.5, colour


def test_too_much_content_is_reported(tmp_path):
    (tmp_path / "big.csv").write_text("a,b\n" + "x,1\n" * 60)
    deck = Deck()
    deck.bullets("T", ["word " * 60] * 8)
    deck.table("T", load(tmp_path / "big.csv"))
    deck.kpi("T", {"A": "word " * 30, "B": "ok"})
    assert set(codes(deck)) == {"TEXT_OVERFLOW", "TABLE_OVERFLOW"}


def test_typed_numbers_are_caught_in_every_layout(pnl):
    deck = Deck()
    deck.section("T", "Up 11%")
    deck.bullets("T", ["Up 12%", ("ok", ["Up 13%"])], notes="Up 14%", caption="Up 15%")
    deck.two_columns("T", ("Up 16%", ["a"]), ("b", ["Up 17%"]))
    deck.table("T", [{"A": "Up 18%", "Up 19%": "x"}])
    with deck.slide("T") as s:
        s.row(s.text("Up 20%"), s.kpi("L", "21%"), s.stack(s.bullets(["Up 22%"])))
    found = " ".join(p.found for p in deck.check())
    assert sorted(re.findall(r"\d+", found)) == [str(n) for n in range(11, 23)]


def test_table_formats_and_alignment(pnl, tmp_path):
    deck = Deck()
    names = {"quarter": "Quarter", "revenue": "Revenue"}
    deck.table("T", pnl, columns=names, fmt={"revenue": "usd_m"})
    assert codes(deck) == []
    table = Presentation(deck.save(tmp_path / "d.pptx").path).slides[0].shapes[1].table
    assert [[c.text for c in row.cells] for row in table.rows] == [
        ["Quarter", "Revenue"], ["2026Q2", "$4.1M"], ["2026Q3", "$4.8M"]]  # fmt: skip
    assert table.cell(1, 1).text_frame.paragraphs[0].alignment == 3  # right
    assert table.cell(1, 0).text_frame.paragraphs[0].alignment == 1  # left


def test_xml_order_that_powerpoint_insists_on(pnl, tmp_path):
    # A wrong order makes PowerPoint offer to repair the file
    deck = Deck()
    deck.bullets("T", ["a", "b"])
    deck.table("T", pnl)
    slides = Presentation(deck.save(tmp_path / "d.pptx").path).slides
    order = ["lnSpc", "spcBef", "spcAft", "buClr", "buFont", "buNone", "buChar", "tabLst", "defRPr"]
    for p in slides[0].element.iter("{*}pPr"):
        names = [order.index(c.tag.split("}")[1]) for c in p]
        assert names == sorted(names)
    order = ["lnL", "lnR", "lnT", "lnB", "lnTlToBr", "lnBlToTr", "noFill", "solidFill"]
    cells = list(slides[1].element.iter("{*}tcPr"))
    assert cells
    for cell in cells:
        names = [order.index(c.tag.split("}")[1]) for c in cell]
        assert names == sorted(names) and len(names) == 5


def test_composed_mistakes(pnl):
    deck = Deck()
    deck.slide("Never entered")
    with deck.slide("Empty"):
        pass
    with deck.slide("Forgot one") as s:
        s.text("lost")
        s.row(s.text("placed"))
    assert set(codes(deck)) == {"UNFINISHED_SLIDE", "EMPTY_SLIDE", "UNPLACED_BLOCK"}
    with deck.slide("T") as s:
        block = s.text("x")
        s.row(block)
        with pytest.raises(ValueError, match="twice"):
            s.row(block)
        with pytest.raises(ValueError, match="widths"):
            s.row(s.text("y"), widths=[1, 2])


def test_errors_inside_a_slide_are_not_hidden(pnl):
    with pytest.raises(KeyError, match="nope"):
        with Deck().slide("T") as s:
            s.row(s.chart(pnl, x="nope", y="revenue"))


def test_side_by_side_text_has_one_size(pnl):
    deck = Deck()
    deck.two_columns("T", ("A", ["short"]), ("B", ["word " * 25] * 5))
    left, right = [s for s in deck.pptx.slides[0].shapes if s.name == "Text"]
    size = [s.text_frame.paragraphs[1].runs[0].font.size for s in (left, right)]
    assert size[0] == size[1] and codes(deck) == []
