"""Builds the same review as a PDF, a Word document and an Excel workbook, with the same calls.

uv run python examples/reports.py [folder]
"""

import sys
from pathlib import Path

from documer import Pdf, Word, Workbook, load

HERE = Path(__file__).parent


def fill(report: Pdf | Word | Workbook) -> None:
    """Everything all three formats can do."""
    sales = load(HERE / "sales.csv", key="quarter")
    regions = load(HERE / "regions.csv")
    q3, q2 = sales["2026Q3", "revenue"], sales["2026Q2", "revenue"]
    growth = q3 / q2 - 1

    report.title("Q3 2026 business review", "Prepared for the leadership team")
    report.text(
        "Revenue reached {rev}, up {growth} on the previous quarter. Costs grew more slowly, "
        "so the gross margin improved to {margin}.",
        rev=q3.usd_m(),
        growth=growth.pct(),
        margin=(1 - sales["2026Q3", "cost"] / q3).pct(1),
    )
    report.kpi(
        "The quarter in figures",
        {
            "Revenue": (q3.usd_m(), "{before} in Q2"),
            "Growth": growth.pct(1),
            "Customers": (sales["2026Q3", "customers"].num(), "at quarter end"),
        },
        before=q2.usd_m(),
    )
    report.chart(
        "Revenue is pulling away from cost",
        sales,
        x="quarter",
        y=["revenue", "cost"],
        fmt="usd_m",
        caption="Revenue and cost by quarter",
    )
    report.table(
        "Quarterly results",
        sales,
        columns={"quarter": "Quarter", "revenue": "Revenue", "cost": "Cost"},
        fmt={"revenue": "usd_m", "cost": "usd_m"},
        caption="Source: finance system",
    )
    if isinstance(report, Workbook):
        report.sheet("Regions")
    report.section("Regions", "Where the revenue comes from")
    totals = {r: regions.filter(region=r).sum("revenue") for r in regions.unique("region")}
    report.chart("Europe leads", totals, kind="bar", fmt="usd_m")
    report.chart("Customers", sales, x="quarter", y="customers", kind="line")
    report.bullets(
        "What to watch",
        [("Concentration", ["The largest accounts renew together"]), "Hiring is slow"],
    )
    report.table("All regions, as written in the file", regions)


def build(folder: Path) -> None:
    folder.mkdir(parents=True, exist_ok=True)
    reports = ((Pdf(), "review.pdf"), (Word(), "review.docx"), (Workbook(), "review.xlsx"))
    for report, name in reports:
        fill(report)
        print(report.save(folder / name))


if __name__ == "__main__":
    build(Path(sys.argv[1] if len(sys.argv) > 1 else HERE))
