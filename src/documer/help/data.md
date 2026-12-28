# Data: loading files and calculating

```python
from documer import load

t = load("sales.csv", key="quarter")  # key = a column whose values are unique
t = load("sales.csv")  # no key: rows are "1", "2", ...
```

Excel: `load("budget.xlsx", key="team", sheet="2026", header=3)`. `header` is the row number
of the column names. Look at the file first, so you know its columns.

| Need | Write |
|---|---|
| One cell | `t["1", "revenue"]` |
| Total, average, number of rows | `t.sum("revenue")`, `t.avg("revenue")`, `t.count()` |
| Some rows | `t.filter(region="EU")`, `t.filter(region=["EU", "US"], quarter="2026Q3")` |
| Column name with a space | `t.filter(**{"Deal size": "Large"})` |
| Groups | `{r: t.filter(region=r).sum("revenue") for r in t.unique("region")}` |
| Row keys, whole column | `t.keys`, `t.column("revenue")` |

Filters match text exactly. For any other rule, choose the rows by key:

```python
big = [k for k in t.keys if t[k, "revenue"] > 4_500_000]
total = sum(t[k, "revenue"] for k in big)
top = max(t.keys, key=lambda k: t[k, "revenue"])  # the winner, worked out and not guessed
ranked = sorted(t.keys, key=lambda k: t[k, "revenue"], reverse=True)[:5]
growth = (t["2", "revenue"] / t["1", "revenue"]) ** (1 / 3) - 1  # yearly rate over 3 years
```

An empty cell, or one like "n/a", is text and can't be used in maths. `sum` and `avg` skip
empty cells but stop on "n/a", so keep only the rows that hold a number:

```python
from documer import Value

t = load("sales.csv", key="quarter")
known = [k for k in t.keys if isinstance(t[k, "revenue"], Value)]
some = t.filter(quarter=known)  # filter on the key column
average, how_many = some.avg("revenue"), some.count()
```

Don't use pandas or `float()` for figures you will show: the link to the source is lost.
