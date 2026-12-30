# Word: documents people go on editing

`Word` takes the same calls as `Deck` and `Pdf`. Content flows down the page, and Word breaks the
pages. Every call adds to the end.

```python
from documer import Word, load

t = load("sales.csv", key="quarter")
rev, cost = t.sum("revenue"), t.sum("cost")

doc = Word()  # or Word(page="letter")
doc.title("Business review", "For the board")
doc.text("Revenue reached {r} at a margin of {m}.", r=rev.usd_m(), m=(1 - cost / rev).pct())
doc.kpi("Headline", {"Revenue": rev.usd_m(), "Cost": (cost.usd_m(), "a comment")})  # 1-4 cards
doc.section("Detail", "Optional subtitle")
doc.chart("Trend", t, x="quarter", y=["revenue", "cost"], kind="line", fmt="usd_m")
doc.table("By quarter", t, columns={"quarter": "Quarter", "cost": "Cost"}, fmt={"cost": "usd_m"})
doc.bullets("Findings", ["Plain item", ("Item with details", ["one", "another"])])
doc.page_break()
doc.text("A closing paragraph.", title="Next steps")
print(doc.save("review.docx"))
```

- `title=None` leaves out the heading of a chart, table, KPI row or list. All of these take
  `caption=`. There are no speaker notes, two-column, build-your-own or custom pages, and no
  themes: people change the look in Word through its styles.
- Headings are real Word headings, so the navigation pane and a table of contents work.
- Charts are native. Their arguments are the same as on slides, see `documer help slides`.
- Tables may be any length: the header is repeated on each page. Too many columns is an error.
- All scripts work, such as Tamil, Hindi or Arabic, and ₹. Use Word instead of `Pdf` for them.
- Errors name a block. Blocks are your calls, counted from 1.
- The proof is `review.docx.proof.json`. `documer verify review.docx` compares every paragraph,
  table cell and chart, also after the file was edited and saved in Word. Tracked deletions count
  as deleted, tracked insertions as part of the text. Comments are not read.
