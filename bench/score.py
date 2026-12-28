"""Score a deck against facts worked out here, without using Documer's own checker.

uv run python bench/score.py <basic|custom> deck.pptx
"""

import csv
import itertools
import json
import re
import sys
from collections import defaultdict
from pathlib import Path

from pptx import Presentation

NUMBER = re.compile(r"(?<![\w.])([$-]*)(\d[\d,]*(?:\.\d+)?)\s?(%|[KkMmBb]\b|million\b|thousand\b)?")
SCALE = {"%": 0.01, "k": 1e3, "m": 1e6, "b": 1e9, "million": 1e6, "thousand": 1e3}
BRIEFS = Path(__file__).parent / "briefs"


def facts(brief: str) -> tuple[dict[str, float], list[float]]:
    """Facts the deck must state, and other values it may state."""
    if brief == "basic":
        rows = list(csv.DictReader(open(BRIEFS / "basic/sales.csv", encoding="utf-8")))
        month, region = defaultdict(float), defaultdict(float)
        for row in rows:
            month[row["month"]] += float(row["revenue"])
            region[row["region"]] += float(row["revenue"])
        total, series = sum(month.values()), list(month.values())
        first, second = sum(series[:6]), sum(series[6:])
        orders = sum(float(row["orders"]) for row in rows)
        must = {"total revenue": total, "total orders": orders, "H2 growth": second / first - 1}
        shares = [value / total for value in region.values()]
        changes = [b / a - 1 for a, b in itertools.combinations(series, 2)]
        extra = [first, second, second - first, total / orders, total / 12, orders / 12]
        return must, [*extra, *series, *region.values(), *shares, *changes]
    rows = list(csv.DictReader(open(BRIEFS / "custom/funnel.csv", encoding="utf-8")))
    leads = [float(row["leads"]) for row in rows]
    must = {row["stage"]: float(row["leads"]) for row in rows}
    must |= {f"step {i}": b / a for i, (a, b) in enumerate(itertools.pairwise(leads), 1)}
    must["overall"] = leads[-1] / leads[0]
    days = [float(row["median_days"]) for row in rows]
    lost = [a - b for a, b in itertools.pairwise(leads)]
    return must, [*days, sum(days), *lost, *(1 - b / a for a, b in itertools.pairwise(leads))]


def texts(shapes):
    for shape in shapes:
        if hasattr(shape, "shapes"):
            yield from texts(shape.shapes)
        elif shape.has_text_frame:
            yield shape.text_frame.text
        elif getattr(shape, "has_table", False):
            yield from (cell.text for row in shape.table.rows for cell in row.cells)


def score(brief: str, path: Path) -> dict:
    must, may = facts(brief)
    seen: set[str] = set()
    unexplained = []
    charts = 0
    for slide in Presentation(path).slides:
        charts += sum(getattr(shape, "has_chart", False) for shape in slide.shapes)
        for text in texts(slide.shapes):
            for match in NUMBER.finditer(text):
                scale = SCALE.get((match[3] or "").lower(), 1)
                digits = match[2].replace(",", "")
                value = float(digits) * scale
                # Correct means right at the precision shown: 18% covers 17.5% to 18.5%
                slack = 0.501 * scale * 10 ** -len(digits.partition(".")[2])
                known = [name for name, fact in must.items() if abs(abs(fact) - value) <= slack]
                seen.update(known)
                plain = not match[1] and not match[3]
                label = plain and value in {*range(13), 2026}  # dates and small counts
                if not known and not label and all(abs(abs(v) - value) > slack for v in may):
                    unexplained.append(f"{match[0]!r} in {text[:80]!r}")
    return {
        "facts_stated": f"{len(seen)}/{len(must)}",
        "missing": sorted(must.keys() - seen),
        "unexplained_numbers": unexplained,  # wrong, or needs a human to look
        "native_charts": charts,
    }


if __name__ == "__main__":
    print(json.dumps(score(sys.argv[1], Path(sys.argv[2])), indent=2, ensure_ascii=False))
