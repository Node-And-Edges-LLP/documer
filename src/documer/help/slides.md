# Slides: the ready-made ones

```python
from documer import Deck, load

t = load("sales.csv", key="quarter")
rev, cost = t.sum("revenue"), t.sum("cost")

deck = Deck()  # or Deck(theme="evening") for a dark look
deck.title("Business review", "For the board")
deck.section("Results", "Optional subtitle")
deck.bullets("Findings", ["Plain item", ("Item with details", ["one", "another"])])
deck.two_columns("Outlook", ("Strengths", ["Low churn"]), ("Risks", ["Slow hiring"]))
deck.kpi("Headline", {"Revenue": rev.usd_m(), "Cost": (cost.usd_m(), "a comment")})  # 1-4 cards
deck.table("From a file", t, columns={"quarter": "Quarter", "cost": "Cost"}, fmt={"cost": "usd_m"})
deck.table(
    "From rows", [{"Item": "Revenue", "Total": rev.usd()}, {"Item": "Cost", "Total": cost.usd()}]
)
deck.save("review.pptx")
```

Any slide but `title` and `section` takes `caption=`, a line under the content. All take
`notes=` for speaker notes. `{name}` placeholders work in every text of the slide.

Room on a slide: a title up to 2 lines, about 6 one-line bullets, 12-15 table rows.

## Charts

```python
deck = Deck()
deck.chart("One series", t, x="quarter", y="revenue", fmt="usd_m")
deck.chart("Two series", t, x="quarter", y=["revenue", "cost"], kind="line", fmt="usd_m")
by_region = {r: t.filter(region=r).sum("revenue") for r in t.unique("region")}
deck.chart("Calculated", by_region, kind="bar", fmt="usd_m")
margin = {k: 1 - t[k, "cost"] / t[k, "revenue"] for k in t.keys}
deck.chart(
    "Several calculated series",
    {"Margin": margin, "Cost share": {k: 1 - v for k, v in margin.items()}},
    fmt="pct",
)
```

- `kind`: column (default), bar (long names, rankings), line (time).
- `fmt`: num (default), pct, usd, usd_k, usd_m, usd_b. Other currencies: `fmt=("€", "M")`, the
  same arguments as `.money()`. Table columns take it too: `fmt={"cost": ("€", "M")}`.
- Pass values without `.usd_m()`. Keep to about 12 categories and 4 series.
- Need another chart type? Draw it yourself, see `documer help custom`.
