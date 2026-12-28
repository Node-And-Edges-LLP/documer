"""Builds review.pptx. Run from the repository: uv run python examples/quarterly_review.py"""

from pathlib import Path

from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches

from documer import Deck, load

here = Path(__file__).parent
sales = load(here / "sales.csv", key="quarter")
q3, q2 = sales["2026Q3", "revenue"], sales["2026Q2", "revenue"]
growth = q3 / q2 - 1
margin = 1 - sales["2026Q3", "cost"] / q3

deck = Deck()
deck.title("Q3 2026 business review", "Prepared for the leadership team")
deck.kpi(
    "Revenue reached {rev}, up {growth} on the previous quarter",
    {
        "Revenue": (q3.usd_m(), "{before} in Q2"),
        "Gross margin": margin.pct(),
        "Customers": (sales["2026Q3", "customers"].num(), "{new} more than Q2"),
    },
    rev=q3.usd_m(),
    growth=growth.pct(),
    before=q2.usd_m(),
    new=(sales["2026Q3", "customers"] - sales["2026Q2", "customers"]).num(),
)
deck.chart(
    "Q3 broke a run of slower growth",
    sales,
    x="quarter",
    y="revenue",
    fmt="usd_m",
    caption="Revenue by quarter. Q3 grew {growth}.",
    growth=growth.pct(),
)
with deck.custom("What each customer brought in this quarter") as slide:
    shape = slide.pptx.shapes.add_shape(
        MSO_SHAPE.RIGHT_ARROW, Inches(0.6), Inches(2.4), Inches(6), Inches(2.4)
    )
    per_customer = q3 / sales["2026Q3", "customers"]
    slide.write(
        shape, "{each} per customer", size=28, bold=True, color="FFFFFF", each=per_customer.usd_k()
    )

print(deck.save(here / "review.pptx"))
