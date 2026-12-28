# Layouts: building a slide from blocks

A slide is a list of rows, and a row is a list of blocks. Blocks size themselves.

```python
from documer import Deck, load

t = load("sales.csv")
rev = t.sum("revenue")
deck = Deck()

with deck.slide("The quarter at a glance", caption="Source: sales.csv") as s:
    s.row(s.kpi("Revenue", rev.usd_m(), "a comment"), s.kpi("Orders", t.sum("cost").num()))
    s.row(
        s.chart(t, x="quarter", y="revenue", kind="line", fmt="usd_m"),
        s.stack(
            s.text("Revenue reached {r}", r=rev.usd_m()),
            s.bullets(["One", "Two"], heading="Why"),
            heights=[1, 2],
        ),
        widths=[2, 1],
        height=2,
    )
```

| Block | Arguments |
|---|---|
| `s.text(text)` | one paragraph |
| `s.bullets(items, heading=None)` | same items as `deck.bullets` |
| `s.kpi(label, figure, comment=None)` | one card |
| `s.chart(source, x, y, kind, fmt)` | same as `deck.chart` without the title |
| `s.table(source, columns, fmt)` | same as `deck.table` without the title |
| `s.stack(*blocks, heights=None)` | blocks on top of each other in one place of a row |

- Pass `{name}` values to the block that uses them. Values for the slide's title or caption
  go to `deck.slide()`.
- `widths`, `heights` and `height` are relative: `height=2` is twice as tall as a row of 1.
- The content area is 12.1 x 5.2 inches, or 4.35 high with a caption. Two rows work well.
- A block does nothing until it is passed to `s.row()`.
