"""Make 100 text boxes and record how many lines Documer predicts for each.

uv run python tools/text_fit/make_samples.py [folder]
Then run read_powerpoint.ps1 on a machine that has PowerPoint.
"""

import json
import random
import sys
from pathlib import Path

from pptx.util import Pt

from documer import Deck, measure

SENTENCES = [
    "Revenue rose across every region, led by renewals in the enterprise segment.",
    "Customers asked for faster onboarding, clearer invoices and fewer hand-offs.",
    "Self-service adoption is well ahead of plan; support volume fell as a result.",
    "We recommend a phased, low-risk roll-out beginning with the finance team.",
    "Working capital improved because receivables were collected earlier than usual.",
    "Three issues remain open: data quality, access rights and month-end timing.",
    "WAVE, AVATAR and TYPOGRAPHY contain letter pairs that fonts often kern.",
    "Illiquid, ill-fitting initiatives (little value, high effort) will be stopped.",
    "Management's view: “good growth, but not yet good enough” — costs come next.",
    "Zürich, Málaga, São Paulo and Kraków move to the shared platform in spring.",
]

folder = Path(sys.argv[1] if len(sys.argv) > 1 else "tools/text_fit")
random.seed(2026)
deck = Deck(strict=False)
samples = []
for number in range(1, 101):
    words = " ".join(random.sample(SENTENCES, 4)).split()
    start = random.randrange(10)
    text = " ".join(words[start : start + random.randint(6, 40)])
    size, bold = random.choice([12, 14, 16, 20, 24, 30, 44]), random.random() < 0.4
    wide = random.randint(200, 860)
    slide = deck.custom()
    shape = slide.pptx.shapes.add_textbox(Pt(40), Pt(20), Pt(wide), Pt(500))
    shape.name = f"Sample {number}"
    deck._frame(shape, 0)
    slide.write(shape, text, size=size, bold=bold)
    samples.append({
        "sample": number, "text": text, "size": size, "bold": bold, "width": wide,
        "predicted": measure.lines(text, size, wide, bold),
    })  # fmt: skip
folder.mkdir(parents=True, exist_ok=True)
deck.save(folder / "samples.pptx")
(folder / "samples.json").write_text(json.dumps(samples, ensure_ascii=False, indent=1), "utf-8")
print(f"Wrote {len(samples)} samples to {folder}")
