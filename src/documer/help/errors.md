# Errors: what each one means

`save()` lists every problem at once. Fix all of them, then run the script again. Errors stop
the save, warnings don't. `deck.check()` returns the same list without saving.

## UNBOUND_NUMBER
A figure was typed instead of coming from data. Load it or calculate it, then pass it as a
`{name}`. If it isn't data, use `deck.allow("...")`. See `documer help numbers`.
It also appears when text is changed after `s.write()`, because the link to the data is lost.

## MISSING_VALUE
The text has `{name}` but `name=` was not passed to that same call. With `deck.slide()`, each
block takes its own values.

## BAD_PLACEHOLDER
The braces hold more than a name, like `{q3.usd_m()}` or `{g:.1f}`. Write `{g}` and pass
`g=growth.pct(1)`.

## UNUSED_VALUE
A value was passed but its `{name}` is not in the text. It is often a misspelled option, such
as `subtitle=` on a slide that has none.

## UNFORMATTED_VALUE
A value was passed without a format. Add `.num()`, `.pct()`, `.usd_m()` or another one.

## TEXT_OVERFLOW
The text doesn't fit even at the smallest size. Shorten it, split the slide, or give the block
more room with `widths`, `heights` or `height`. In a custom slide, enlarge the shape.

## TABLE_OVERFLOW
Too many rows for a slide. Show the ones that matter (top 10, or a filter), or use more slides.
In a PDF or Word document: too many columns. Choose fewer with `columns=`.

## CROWDED_CHART
Over 40 categories. Group them, for example by month instead of day.

## UNPLACED_BLOCK
A block was made with `s.text()`, `s.chart()` or similar but not passed to `s.row()`.

## EMPTY_SLIDE
`deck.slide()` was used without any `s.row()`.

## UNFINISHED_SLIDE
`deck.slide()` must be used as `with deck.slide("Title") as s:`.

## UNVERIFIED_CHART
A chart was added with python-pptx, so its numbers can't be traced. Use `deck.chart()` or
`s.chart()` if one fits. Otherwise tell the user to check it.

## UNVERIFIED_IMAGE
Numbers inside a picture can't be read. Tell the user to check it.

## UNVERIFIED_FORMULA
A formula was added to a workbook with `book.openpyxl`. Its result is only known to Excel. Do
the calculation with loaded values if you can. Otherwise tell the user to check it.

## UNSUPPORTED_CHARACTER
The PDF's font can't draw a character, such as ₹ or →. Write it differently ("INR", "to"), or
pass a font that has it: `Pdf(font=("arial.ttf", "arialbd.ttf"))`. Arabic, Hebrew and Indian
scripts can't be drawn in a PDF at all. Use `Word`, a deck or a workbook for them.

## NUMBER_CHANGED
From `documer verify`: a figure on the slide is no longer the one that was saved.

## TEXT_CHANGED
From `documer verify`: wording was edited or moved, but no figures changed.

## CHART_CHANGED
From `documer verify`: the numbers behind a chart were edited, or a chart in a workbook
draws other cells than before.

## FILE_CHANGED
From `documer verify`: a PDF was saved again with the same text. Shapes or notes may have been
added on top. Look at it, or build it again.

## CHART_ADDED
From `documer verify`: a chart was added after saving.

## SOURCE_CHANGED
From `documer verify`: a data file is different from when the deck was made. Run the script
again to update the deck.

## SOURCE_MISSING
From `documer verify`: a data file was not found. Pass its folder with `--data`.
