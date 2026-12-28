from decimal import Decimal

import pytest

from documer import load
from documer.data import parse_number


@pytest.mark.parametrize(
    ("text", "number"),
    [
        ("1234", "1234"), ("1,234.50", "1234.50"), ("$1,200", "1200"), ("-3", "-3"),
        ("(500)", "-500"), ("12%", "0.12"), ("-$5", "-5"), (".5", "0.5"), ("0", "0"),
        ("1.234,5", None), ("12,34", None), ("00123", None), ("2026Q3", None), ("", None),
        ("$", None), ("n/a", None), ("1e5", None),
    ],
)  # fmt: skip
def test_parse_number(text, number):
    assert parse_number(text) == (None if number is None else Decimal(number))


def test_arithmetic_records_its_origin(pnl):
    growth = pnl["2026Q3", "revenue"] / pnl["2026Q2", "revenue"] - 1
    assert growth.pct().text == "18%"
    assert growth.origin == "(pnl[2026Q3].revenue / pnl[2026Q2].revenue) - 1"
    assert growth.sources == {"pnl.csv"}


def test_grouping_in_origin_is_unambiguous(pnl):
    a, b = pnl["2026Q3", "revenue"], pnl["2026Q2", "revenue"]
    assert (a - (b - 1)).origin != ((a - b) - 1).origin
    assert (-(a - b) * 2).origin == "-(pnl[2026Q3].revenue - pnl[2026Q2].revenue) * 2"


def test_formatting(pnl):
    revenue = pnl["2026Q3", "revenue"]
    assert revenue.usd().text == "$4,820,000"
    assert revenue.usd_m().text == "$4.8M"
    assert (-revenue).usd_m().text == "-$4.8M"
    assert revenue.money("₹", "K", 0).text == "₹4,820K"
    assert (revenue * 0 - 0.001).pct().text == "0%"  # never "-0%"
    assert (revenue / 2410000).times().text == "2.0x"


def test_rounding_is_half_up(pnl):
    assert (pnl["2026Q3", "revenue"] * 0 + 0.125).pct().text == "13%"


def test_aggregates_and_filters(pnl):
    assert pnl.sum("revenue") == 8905000
    assert pnl.avg("revenue") == 4452500
    assert pnl.filter(region="EU").sum("revenue") == 4085000
    assert pnl.filter(region="EU").sum("revenue").origin == "sum(pnl(region=EU).revenue)"
    assert sum(pnl.column("cost")).origin == "pnl[2026Q2].cost + pnl[2026Q3].cost"
    assert pnl.unique("region") == ["EU", "US"]
    with pytest.raises(ValueError, match="check the filter"):
        pnl.filter(region="Mars").sum("revenue")


def test_comparison(pnl):
    assert pnl["2026Q3", "revenue"] > pnl["2026Q2", "revenue"] > 0
    assert max(pnl.column("revenue")) == 4820000


def test_errors_list_the_choices(pnl):
    with pytest.raises(KeyError, match="2026Q2"):
        pnl["2025Q1", "revenue"]
    with pytest.raises(KeyError, match="region"):
        pnl["2026Q3", "profit"]
    with pytest.raises(ZeroDivisionError, match="pnl"):
        pnl["2026Q3", "revenue"] / (pnl["2026Q3", "revenue"] * 0)


@pytest.mark.parametrize(
    ("content", "message"),
    [
        ("a,b\n", "at least one data row"),
        ("a,a\n1,2\n", "duplicate"),
        ("a,b\n1\n", "row 1 has 1 cells"),
        ("a,b\nx,1\nx,2\n", "twice"),
    ],
)
def test_bad_files_are_refused(tmp_path, content, message):
    path = tmp_path / "bad.csv"
    path.write_text(content)
    with pytest.raises(ValueError, match=message):
        load(path, key="a")


def test_excel_byte_order_mark(tmp_path):
    path = tmp_path / "bom.csv"
    path.write_text("name,n\nx,1\n", encoding="utf-8-sig")
    assert load(path, key="name")["x", "n"] == 1


def test_same_file_name_in_two_folders(tmp_path):
    for folder in "ab":
        (tmp_path / folder).mkdir()
        (tmp_path / folder / "s.csv").write_text(f"k,v\nx,{ord(folder)}\n")
    a, b = (load(tmp_path / f / "s.csv", key="k") for f in "ab")
    assert a["x", "v"].sources != b["x", "v"].sources
