# Custom: drawing your own slide

`deck.custom()` gives a slide with a title and an empty area. `s.pptx` is the python-pptx
slide, so anything python-pptx can do works. The slide is 13.33 x 7.5 inches. Draw between
1.75 and 6.95 inches from the top, with 0.6 inch margins at the sides.

```python
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.util import Inches

from documer import Deck, load

t = load("sales.csv")
deck = Deck()
look = deck.theme  # paper, ink, muted, accent, surface, rule and series, as "0B5C7D" text

with deck.custom("From revenue to margin") as s:
    shapes = s.pptx.shapes
    parts = [("Revenue", t.sum("revenue")), ("Cost", t.sum("cost"))]
    wide, gap = 3.5, 0.8
    for i, (name, value) in enumerate(parts):
        left = 0.6 + i * (wide + gap)
        box = shapes.add_shape(
            MSO_SHAPE.RECTANGLE, Inches(left), Inches(2.5), Inches(wide), Inches(1.5)
        )
        box.fill.solid()
        box.fill.fore_color.rgb = RGBColor.from_string(look.surface)
        box.line.fill.background()
        s.write(box, "{name}: {v}", size=20, bold=True, name=name, v=value.usd_m())
        if i:
            y = Inches(3.25)
            shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(left - gap), y, Inches(left), y)
    note = shapes.add_textbox(Inches(0.6), Inches(4.5), Inches(8), Inches(0.5))
    s.write(note, "Totals for all quarters", size=14, color=look.muted)
```

- `s.write(shape, text, size=18, bold=False, color=None, **values)` replaces the shape's text.
  It works on shapes and text boxes. Use it instead of `text_frame.text`,
  and don't add runs or paragraphs afterwards. For two sizes, use two text boxes.
- Values for the slide's title go to `deck.custom("Up {g}", g=growth.pct())`.
- `color` is hex text such as `"FFFFFF"`. Set it when the shape has a dark fill.
- Set alignment after writing: `box.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER`.
- Size shapes by data with `float(value / largest)`. That is safe, since it isn't text.
- Overlaps are not checked here, so work out positions from one formula, as above.
- Charts and pictures you add yourself are saved with a warning, since their numbers can't be
  traced. Tell the user.
