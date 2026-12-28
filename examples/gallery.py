"""Builds 20 decks that between them use every feature. The tests check each one.

uv run python examples/gallery.py [folder]
"""

import sys
from collections.abc import Callable
from pathlib import Path

from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.util import Inches

from documer import Deck, Table, load

HERE = Path(__file__).parent
DECKS: dict[str, Callable[[], Deck]] = {}
CUSTOM = {"17-custom-process", "18-custom-timeline", "19-mixed-levels"}


def deck(make: Callable[[], Deck]) -> Callable[[], Deck]:
    DECKS[f"{len(DECKS) + 1:02d}-{make.__name__.replace('_', '-')}"] = make
    return make


def sales() -> Table:
    return load(HERE / "sales.csv", key="quarter")


def regions() -> Table:
    return load(HERE / "regions.csv")


def by(table: Table, group: str, column: str) -> dict:
    return {name: table.filter(**{group: name}).sum(column) for name in table.unique(group)}


@deck
def title_only() -> Deck:
    d = Deck()
    d.title("Annual report 2026")
    return d


@deck
def long_titles() -> Deck:
    d, total = Deck(), regions().sum("revenue").usd_m()
    words = "A deliberately long title that has to wrap onto a second line, because agents write "
    d.title(words + "them, and it still has to fit: {t}", "And a subtitle " * 8, t=total)
    d.bullets(words + "them: {t}", ["One short point"], t=total)
    return d


@deck
def sections_ledger() -> Deck:
    d = Deck()
    d.section("Where we stand", "Results for the year so far")
    d.section("What comes next")
    return d


@deck
def sections_evening() -> Deck:
    d = Deck(theme="evening")
    d.title("Evening theme", "The same layouts on a dark background")
    d.section("Where we stand", "Results for the year so far")
    return d


@deck
def bullet_levels() -> Deck:
    d, s = Deck(), sales()
    d.bullets(
        "Three things changed this quarter",
        [
            ("Revenue rose to {rev}", ["Enterprise renewals led", "Self-service stayed flat"]),
            ("Costs grew more slowly than revenue", ["Hiring moved to next quarter"]),
            "The customer base passed {n}",
        ],
        caption="Figures from the finance system",
        notes="Pause here for questions. Revenue was {rev}.",
        rev=s["2026Q3", "revenue"].usd_m(),
        n=s["2026Q3", "customers"].num(),
    )
    return d


@deck
def many_bullets() -> Deck:
    d = Deck()
    point = "A point long enough to wrap when it is set at the largest size on this slide, twice"
    d.bullets("Ten points shrink to fit", [point] * 10)
    return d


@deck
def two_columns() -> Deck:
    d, s = Deck(), sales()
    d.two_columns(
        "Growth is healthy, but it depends on few customers",
        ("Strengths", ["Revenue up {g} on last quarter", "Margins held", "Low churn"]),
        ("Risks", [("Concentration", ["Largest accounts renew together"]), "Slow hiring"]),
        caption="Assessment by the finance team",
        g=(s["2026Q3", "revenue"] / s["2026Q2", "revenue"] - 1).pct(),
    )
    return d


@deck
def kpi_one_to_four() -> Deck:
    d, s = Deck(), sales()
    rev, cost = s["2026Q3", "revenue"], s["2026Q3", "cost"]
    cards = {
        "Revenue": (rev.usd_m(), "Quarter to September"),
        "Cost": cost.usd_m(),
        "Gross margin": (1 - cost / rev).pct(1),
        "Customers": (s["2026Q3", "customers"].num(), "Active at quarter end"),
    }
    for count in range(1, 5):
        d.kpi("The quarter in figures", dict(list(cards.items())[:count]))
    return d


@deck
def kpi_long_values() -> Deck:
    d, s = Deck(theme="evening"), sales()
    totals = {f"Total {c}": s.sum(c).usd(2) for c in ("revenue", "cost")}
    d.kpi("Exact totals shrink to one line", totals | {"Quarters": s.count().num()})
    d.kpi(
        "Four exact totals", totals | {f"Average {c}": s.avg(c).usd(2) for c in ("revenue", "cost")}
    )
    return d


@deck
def chart_kinds() -> Deck:
    d, s = Deck(), sales()
    for kind in ("column", "bar", "line"):
        d.chart("Revenue by quarter", s, x="quarter", y="revenue", kind=kind, fmt="usd_m")
    return d


@deck
def chart_series_evening() -> Deck:
    d, s = Deck(theme="evening"), sales()
    for kind in ("column", "bar", "line"):
        d.chart(
            "Revenue is pulling away from cost",
            s,
            x="quarter",
            y=["revenue", "cost"],
            kind=kind,
            fmt="usd_m",
            caption="Revenue and cost by quarter",
        )
    return d


@deck
def chart_grouped() -> Deck:
    d, r = Deck(), regions()
    d.chart("Europe leads", by(r, "region", "revenue"), kind="bar", fmt="usd_m")
    nested = {year: by(r.filter(year=year), "region", "revenue") for year in r.unique("year")}
    d.chart("Every region grew", nested, fmt="usd_m")
    return d


@deck
def table_from_file() -> Deck:
    d = Deck()
    d.table(
        "Quarterly results",
        sales(),
        columns={
            "quarter": "Quarter",
            "revenue": "Revenue",
            "cost": "Cost",
            "customers": "Customers",
        },
        fmt={"revenue": "usd_m", "cost": "usd_m"},
        caption="Source: finance system",
    )
    d.table("As written in the file", regions(), columns=["region", "year", "product", "revenue"])
    return d


@deck
def table_from_rows() -> Deck:
    d, r = Deck(theme="evening"), regions()
    total = r.sum("revenue")
    rows = [
        {"Region": name, "Revenue": value.usd_m(), "Share": (value / total).pct()}
        for name, value in by(r, "region", "revenue").items()
    ]
    d.table("Two regions bring in most of the revenue", rows)
    return d


@deck
def table_with_long_text() -> Deck:
    d = Deck()
    long = "A comment that is long enough to wrap inside its cell, as review comments usually do"
    rows = [
        {"Area": area, "Owner": "Finance", "Comment": long, "Status": "Open"}
        for area in ("Reporting", "Access rights", "Month-end close", "Forecasting")
    ]
    d.table("Open review points", rows)
    return d


@deck
def composed_dashboard() -> Deck:
    d, s, r = Deck(), sales(), regions()
    rev = s["2026Q3", "revenue"]
    with d.slide("The quarter at a glance", caption="All figures from finance") as p:
        p.row(
            p.kpi("Revenue", rev.usd_m()),
            p.kpi("Customers", s["2026Q3", "customers"].num()),
            p.kpi("Revenue per customer", (rev / s["2026Q3", "customers"]).usd_k()),
            height=1,
        )
        p.row(
            p.chart(s, x="quarter", y="revenue", fmt="usd_m"),
            p.chart(by(r, "region", "revenue"), kind="bar", fmt="usd_m"),
            height=2,
        )
    return d


@deck
def custom_process() -> Deck:
    d, s = Deck(), sales()
    with d.custom("How an order becomes revenue") as p:
        for index, step in enumerate(("Order", "Delivery", "Invoice", "Payment")):
            box = p.pptx.shapes.add_shape(
                MSO_SHAPE.CHEVRON, Inches(0.6 + 3.05 * index), Inches(2.6), Inches(3), Inches(1.4)
            )
            p.write(box, step, size=18, bold=True, color="FFFFFF")
        note = p.pptx.shapes.add_textbox(Inches(0.6), Inches(4.6), Inches(12), Inches(0.6))
        p.write(note, "Last quarter this brought in {r}", r=s["2026Q3", "revenue"].usd_m())
    return d


@deck
def custom_timeline() -> Deck:
    d, s = Deck(theme="evening"), sales()
    with d.custom("Customers over the year") as p:
        p.pptx.shapes.add_connector(
            MSO_CONNECTOR.STRAIGHT, Inches(0.6), Inches(3.9), Inches(12.7), Inches(3.9)
        )
        for index, quarter in enumerate(s.keys):
            left = Inches(0.9 + 3.1 * index)
            dot = p.pptx.shapes.add_shape(
                MSO_SHAPE.OVAL, left, Inches(3.8), Inches(0.2), Inches(0.2)
            )
            dot.name = f"Marker {quarter}"
            text = p.pptx.shapes.add_textbox(left, Inches(4.2), Inches(2.5), Inches(0.9))
            count = s[quarter, "customers"].num()
            p.write(text, "{q}: {n} customers", size=18, q=s[quarter, "quarter"], n=count)
    return d


@deck
def mixed_levels() -> Deck:
    d, s = Deck(), sales()
    d.title("Quarterly review", "Every level in one deck")
    d.kpi("Revenue held up", {"Revenue": s["2026Q3", "revenue"].usd_m()})
    with d.slide("Detail") as p:
        side = p.stack(
            p.text("Revenue and customers rose together."), p.kpi("Quarters", s.count().num())
        )
        p.row(p.table(s, fmt={"revenue": "usd_m", "cost": "usd_m"}), side, widths=[2, 1])
    with d.custom("Drawn by hand") as p:
        shape = p.pptx.shapes.add_shape(
            MSO_SHAPE.DONUT, Inches(4.5), Inches(2), Inches(4), Inches(4)
        )
        margin = 1 - s["2026Q3", "cost"] / s["2026Q3", "revenue"]
        p.write(shape, "{m}", size=32, bold=True, m=margin.pct())
    return d


@deck
def from_excel() -> Deck:
    d = Deck()
    plan = load(HERE / "budget.xlsx", key="Team", sheet="Budget", header=3)
    d.table(
        "Budget and actual by team", plan, fmt={"Budget": "usd_k", "Actual": "usd_k", "Used": "pct"}
    )
    d.chart("Spending against budget", plan, x="Team", y=["Budget", "Actual"], fmt="usd_k")
    return d


if __name__ == "__main__":
    folder = Path(sys.argv[1] if len(sys.argv) > 1 else "gallery")
    folder.mkdir(parents=True, exist_ok=True)
    for name, make in DECKS.items():
        print(make().save(folder / f"{name}.pptx"))
