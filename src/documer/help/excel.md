# Excel: workbooks with real numbers

`Workbook` takes the same calls as `Deck`. Content goes down the current sheet. Formatted
values become real numbers with a number format, so $4.8M holds 4820000 and can be calculated
with. Inside a sentence they are text.

```python
from documer import Workbook, load

t = load("sales.csv", key="quarter")
rev, cost = t.sum("revenue"), t.sum("cost")

book = Workbook()
book.sheet("Summary")
book.title("Business review", "For the board")
book.text("Revenue reached {r}.", r=rev.usd_m())
book.kpi("Headline", {"Revenue": rev.usd_m(), "Cost": (cost.usd_m(), "a comment")})
book.chart("Trend", t, x="quarter", y=["revenue", "cost"], kind="line", fmt="usd_m")
book.sheet("Detail")
book.table("By quarter", t, fmt={"revenue": "usd_m"}, caption="Source: finance")
book.write("H2", "Margin")
book.write("I2", (1 - cost / rev).pct(1))
print(book.save("review.xlsx"))
```

- Also `section`, `bullets` and `caption=`, as on slides. `title=None` leaves out a heading.
  There are no notes, two-column, build-your-own or custom sheets, and only one theme.
- Charts are native. The numbers they draw are on a last sheet called "Chart data".
- `book.write(cell, text, **values)` fills one cell of the current sheet. Pick cells away from
  the other content, which starts in column A.
- For anything else, `book.openpyxl` is the openpyxl workbook. Numbers typed there stop the
  save like any other. Formulas and charts added there are saved with a warning: tell the user.
- Save under another name than the data file.
- The proof is `review.xlsx.proof.json`. `documer verify review.xlsx` compares every cell by
  its place, so inserting or sorting rows shows up as changes.
