# Documer

**Documents whose numbers trace back to your data.** A Python library for AI agents that
create PowerPoint decks, PDF reports, Word documents and Excel workbooks. Built by [Node And Edges](https://github.com/Node-And-Edges-LLP).

> Early development. Not on PyPI yet, and the API will change.

An agent asked for a quarterly review can write "revenue grew 25%" when the data says 18%.
With Documer the agent writes the story, and the figures come from the file:

```python
from documer import Deck, load

sales = load("sales.csv", key="quarter")
growth = sales["2026Q3", "revenue"] / sales["2026Q2", "revenue"] - 1

deck = Deck()
deck.title("Revenue grew {growth}", growth=growth.pct())
deck.save("review.pptx")
```

If the agent types the figure instead, nothing is saved, and it is told how to fix it:

```
documer.errors.DocumerError: 1 problem(s), nothing was saved
  error: slide 1, Title 1: UNBOUND_NUMBER "25%". Pass it as a {placeholder} from loaded data, ...
```

Each document comes with a `.proof.json` listing the file, cell and calculation behind every
figure. Slides, Word documents, workbooks and their charts are native and editable.

## What works today

- **Data:** CSV and Excel, with arithmetic, sums, averages and filters that remember their
  source
- **Ready-made slides:** title, section, bullets, two columns, KPI, chart (column, bar,
  line) and table
- **Build your own:** rows of text, bullets, KPI, chart and table blocks that size themselves
- **Custom slides:** full `python-pptx` access. Typed numbers are still caught there.
- **PDF reports:** `Pdf()` takes the same calls (title, section, text, bullets, KPI, chart,
  table) and flows over as many pages as needed
- **Word documents:** `Word()` takes them too, with real headings and styles, native charts, and
  text in any script
- **Excel workbooks:** `Workbook()` takes them too, on one or more sheets, with real numbers in
  the cells and native charts
- Two themes, speaker notes, and text that is too long is reported before saving
- The same script and data give the same content

Check a finished document later. This finds figures edited by hand, and data files that
changed since:

```
$ documer verify review.pptx
CHANGED: review.pptx, 13 figures on record
  error: slide 2, Title 1: NUMBER_CHANGED "$4.8M, 18% became $5.8M, 18%". Not from the data. ...
```

`documer help` lists short guides for agents, and `documer help TEXT_OVERFLOW` explains an
error.

In a first trial, Claude models given only the skill made a valid deck within 3 runs on 10
of 10 briefs. Next: PowerPoint checks, a trial with another agent, and a benchmark.

## Limits

- It guards against mistakes, not deliberate cheating. An agent can edit the data or call
  `allow()`, but both show up in the proof file. The proof file itself is not signed.
- It proves where a number came from, not that the sentence around it is fair. "Nearly
  doubled" is not checked.
- Small counts such as "3 regions" are warnings, not errors.
- Numbers inside images and hand-made charts can't be traced. They are reported.
- In a PDF, only text is compared: shapes drawn over it later can't be seen, so any later save
  is a warning. ₹, Greek or Cyrillic need a font file, and Indian or Arabic scripts can't be
  drawn.
- In a Word document, comments are not compared, and pictures added later are only reported.
- In a workbook, cells are compared by place, so sorting or inserting rows shows as changes.
- Text fit is predicted, and has not yet been compared with PowerPoint itself.
- Documer is not a sandbox. The agent's code runs with whatever access you give it.

## Try it

```
uv sync
uv run python examples/quarterly_review.py
uv run python examples/reports.py
```

To let an agent use it, copy [skills/documer](skills/documer) into its skills folder.

See `examples/gallery.py` for 20 decks that use every feature.

## Develop

`uv run pytest`, `uv run ruff check .`, `uv run mypy src`. Licence: Apache-2.0.
