# PDF: reports for reading and printing

`Pdf` takes the same calls as `Deck`, but content flows down the page and breaks onto new pages
by itself. Every call adds to the end.

```python
from documer import Pdf, load

t = load("sales.csv", key="quarter")
rev, cost = t.sum("revenue"), t.sum("cost")

pdf = Pdf()  # or Pdf(theme="evening", page="letter")
pdf.title("Business review", "For the board")
pdf.text("Revenue reached {r} at a margin of {m}.", r=rev.usd_m(), m=(1 - cost / rev).pct())
pdf.kpi("Headline", {"Revenue": rev.usd_m(), "Cost": (cost.usd_m(), "a comment")})  # 1-4 cards
pdf.section("Detail", "Optional subtitle")
pdf.chart("Trend", t, x="quarter", y=["revenue", "cost"], kind="line", fmt="usd_m")
pdf.table("By quarter", t, columns={"quarter": "Quarter", "cost": "Cost"}, fmt={"cost": "usd_m"})
pdf.bullets("Findings", ["Plain item", ("Item with details", ["one", "another"])])
pdf.page_break()
pdf.text("A closing paragraph.", title="Next steps")
print(pdf.save("review.pdf"))
```

- `title=None` leaves out the heading of a chart, table, KPI row or list. All of these take
  `caption=`. There are no speaker notes, two-column, build-your-own or custom pages.
- Tables may be any length: the header is repeated on each page. Too many columns is an error.
- Chart arguments are the same as on slides, see `documer help slides`.
- The built-in font covers Western European text and €, £ and ¥. For ₹, arrows, Greek or
  Cyrillic, pass a font file: `Pdf(font=("arial.ttf", "arialbd.ttf"))`, regular and bold.
- Errors name a block. Blocks are your calls, counted from 1.
- The proof is `review.pdf.proof.json`. `documer verify review.pdf` compares the text of every
  page. It can't see shapes drawn on top, but warns when the file was saved again.
