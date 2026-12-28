# Numbers: getting figures into text

Write `{name}` in the text and pass a formatted value with that name to the same call:

```python
from documer import Deck, load

t = load("sales.csv")
q2, q3 = t["1", "revenue"], t["2", "revenue"]
deck = Deck()
deck.bullets(
    "Revenue grew {g}", ["From {a} to {b}"], g=(q3 / q2 - 1).pct(), a=q2.usd_m(), b=q3.usd_m()
)
```

Only a plain name goes in the braces. `{q3.usd_m()}`, `{g:.1f}` and f-strings don't work.

| Format | 4820000 or 0.183 becomes |
|---|---|
| `.num()`, `.num(1)` | 4,820,000 and 4,820,000.0 |
| `.usd()`, `.usd_k()`, `.usd_m()`, `.usd_b()` | $4,820,000, $4,820.0K, $4.8M, $0.0B |
| `.money("€", "M", 2)` | €4.82M (units "", "K", "M", "B") |
| `.pct()`, `.pct(1)` | 18% and 18.3% |
| `.times()` | 0.2x |

- A sign, currency or unit may be typed around a value: `"+{g}"`, `"{n} days"`.
- Negative values print as -$4.8M. For a fall, use `abs(change).pct()` with "down {drop}".
- Percentage points: `((a - b) * 100).num(1)` with "{p} points".
- Counts are data too: `t.count().num()` instead of a typed 12.
- Years, dates and names such as "Phase 2" or "ISO 27001" may be typed.
- A number that comes from the user's request and not from a file:
  `deck.allow("90-day", "from the brief")` before saving. It is recorded in the proof.
