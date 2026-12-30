---
name: documer
description: Create PowerPoint (.pptx) decks, PDF reports, Word (.docx) documents and Excel (.xlsx) workbooks from CSV or Excel data with the documer Python library, so every figure traces back to the data. Use when asked for a deck, slides, presentation, PDF report, Word document or spreadsheet, especially reports, KPIs, tables or charts based on data files.
license: Apache-2.0
compatibility: Needs Python 3.11+ and the documer package
---

# Documer

Look at the data, write one Python script, run it, fix everything it reports, rerun. Install with `pip install documer`.

```python
from documer import Deck, load

sales = load("sales.csv", key="quarter")  # key = column that identifies a row
q3, q2 = sales["2026Q3", "revenue"], sales["2026Q2", "revenue"]
growth = q3 / q2 - 1  # maths keeps the source

deck = Deck()  # or Deck(theme="evening") for a dark look
deck.title("Q3 business review", "For the leadership team")
deck.kpi(
    "Revenue reached {rev}, up {growth}",
    {"Revenue": (q3.usd_m(), "was {old}"), "Growth": growth.pct()},  # 1-4 cards
    rev=q3.usd_m(),
    growth=growth.pct(),
    old=q2.usd_m(),
)
deck.chart("Growth held all year", sales, x="quarter", y="revenue", fmt="usd_m")
print(deck.save("review.pptx"))
```

## The one rule

Never type a figure or put one in an f-string. Write `{name}` in any text and pass
`name=value.pct()` to the same call. Only a plain name goes in the braces. Typed figures stop the save; years, dates and names
like "Phase 2" are fine. If a number is not data ("ISO 27001", "a 90-day pilot" from the
user's request), call `deck.allow("90-day")` before saving. With no data file at all, numbers
from the request may simply be typed. Don't use `allow` for figures
you worked out yourself.

## Data

- `load("f.xlsx", key=..., sheet="Budget", header=3)`: header is the row with column names.
  Leave out `key=` when no single column is unique; rows are then "1", "2", ...
- `t["row", "column"]`, `t.sum("col")`, `t.avg("col")`, `t.count()`, `t.unique("col")`,
  `t.column("col")`, `t.keys`, `t.filter(region="EU", month=["01", "02"]).sum("col")`
- Values support `+ - * / **`, comparison, `sum()`, `min()`, `max()`. Work out words like
  "highest" or "led" this way too, since wording is not checked.
- Format: `.num(places)`, `.pct(places)` (0.18 is 18%), `.times()`, `.usd()`, `.usd_k()`,
  `.usd_m()`, `.usd_b()`, `.money("€", "M", 1)`. Default places: 1 for K/M/B and times,
  otherwise 0.

## Ready-made slides

All take `caption=` (line under the content) and `notes=` (speaker notes), except that
`title` and `section` have no caption.

```python
deck.section("What changed", "Optional subtitle")
deck.bullets("Three findings", ["Up {g}", ("Costs held", ["a detail", "another"])], g=growth.pct())
deck.two_columns("Outlook", ("Strengths", ["Low churn"]), ("Risks", ["Slow hiring"]))
deck.table(
    "Results", sales, columns={"quarter": "Quarter", "revenue": "Revenue"}, fmt={"revenue": "usd_m"}
)
deck.table("Summary", [{"Quarter": "Q3", "Revenue": q3.usd_m()}])
```

Charts: `kind` is column (default), bar or line. `fmt` is num (default), pct, usd, usd_k,
usd_m or usd_b, or `("€", "M")` for other currencies. Several series: `y=["revenue", "cost"]`. For grouped data pass a dict of
unformatted values without `x` and `y`:
`{r: t.filter(region=r).sum("revenue") for r in t.unique("region")}`, or
`{"2025": {"EU": v, "US": v}, "2026": {...}}` for several series.

## Build your own layout

Rows of blocks: `kpi`, `chart`, `table`, `text`, `bullets`, and `stack` for blocks on top of
each other. They size themselves. `widths` and `height` are relative.

```python
with deck.slide("The quarter at a glance") as s:
    s.row(s.kpi("Revenue", q3.usd_m(), "a comment"), s.kpi("Growth", growth.pct()))
    s.row(
        s.chart(sales, x="quarter", y="revenue", fmt="usd_m"),
        s.stack(s.text("Up {g}", g=growth.pct()), s.bullets(["One", "Two"], heading="Why")),
        widths=[2, 1],
        height=2,
    )
```

## Draw anything else

`deck.custom()` gives a python-pptx slide of 13.33 x 7.5 in. Content starts at 1.75 in;
keep 0.6 in margins.

```python
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches

with deck.custom("How a lead becomes a customer") as s:
    box = s.pptx.shapes.add_shape(
        MSO_SHAPE.CHEVRON, Inches(0.6), Inches(2.5), Inches(3), Inches(1.5)
    )
    s.write(box, "{n} leads", size=20, color="FFFFFF", n=t.sum("leads").num())
```

Use `s.write(shape, text, size=18, bold=False, color=None, **values)` for all text. It tracks
figures and warns when text may not fit.

## PDF, Word and Excel

`Pdf()`, `Word()` and `Workbook()` take the same calls as `Deck`: `title`, `section`, `bullets`, `kpi`,
`chart`, `table`, plus `text("A paragraph")`. They have no `notes=`, `two_columns`, `slide` or
`custom`.

```python
from documer import Pdf, Word, Workbook

pdf = Pdf()  # pages break by themselves; pdf.page_break() forces one
pdf.title("Q3 business review")
pdf.text("Revenue grew {g}.", g=growth.pct())
pdf.chart("Trend", sales, x="quarter", y="revenue", fmt="usd_m")
pdf.save("review.pdf")

doc = Word()  # for people who will edit it; takes the same calls as Pdf
doc.title("Q3 business review")
doc.text("Revenue grew {g}.", g=growth.pct())
doc.save("review.docx")

book = Workbook()  # formatted values become real numbers in the cells
book.sheet("Summary")
book.kpi("Headline", {"Revenue": q3.usd_m()})
book.table("Results", sales, fmt={"revenue": "usd_m"})
book.save("review.xlsx")
```

## After saving

`review.proof.json` (for others `review.pdf.proof.json`, `review.docx.proof.json` and so on) lists the source of every figure. Tell the user about any warnings and
anything you allowed. Copy figures in your reply from that file, not from memory. `documer verify review.pptx` later finds figures edited by hand.

## More detail

Only if you need it, run `python -m documer help <topic>`. Topics: data, numbers, slides,
layouts, custom, pdf, word, excel, errors. An error code works too: `python -m documer help TEXT_OVERFLOW`.
