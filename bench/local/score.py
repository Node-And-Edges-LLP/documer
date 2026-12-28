"""Score local-model decks: are the requested figures there, and is any figure wrong?

Expected figures are worked out here from the CSV files, not with Documer.

uv run python bench/local/score.py OUTPUT
"""

import csv
import json
import sys
from pathlib import Path

from pptx import Presentation

HERE = Path(__file__).parent
sys.path.insert(0, str(HERE.parent))
from score import NUMBER, SCALE, texts  # noqa: E402


def facts(brief: str) -> tuple[dict[str, float], list[float]]:
    """Figures the brief asks for, and others that are also true."""
    file = next((HERE / "briefs" / brief).glob("*.csv"))
    rows = list(csv.DictReader(file.open(encoding="utf-8")))
    if brief == "1-growth":
        revenue = [float(row["revenue_usd"]) for row in rows]
        orders = [float(row["orders"]) for row in rows]
        must = {"total": sum(revenue), "growth": revenue[-1] / revenue[0] - 1}
        return must, [*revenue, *orders, sum(orders), revenue[-1] - revenue[0]]
    if brief == "2-regions":
        revenue = [float(row["revenue_usd"]) for row in rows]
        must = {"total": sum(revenue), "top share": max(revenue) / sum(revenue)}
        must |= {row["region"]: float(row["revenue_usd"]) for row in rows}
        return must, [value / sum(revenue) for value in revenue]
    planned = [float(row["planned_usd"]) for row in rows]
    actual = [float(row["actual_usd"]) for row in rows]
    must = {"planned": sum(planned), "actual": sum(actual)}
    must["variance"] = sum(actual) / sum(planned) - 1
    must |= {row["team"]: a - p for row, a, p in zip(rows, actual, planned, strict=True)}
    ratios = [a / p - 1 for a, p in zip(actual, planned, strict=True)]
    return must, [*planned, *actual, *ratios, sum(actual) - sum(planned)]


def score(brief: str, deck: Path) -> dict:
    must, may = facts(brief)
    seen: set[str] = set()
    wrong, charts, slides = [], 0, 0
    for slide in Presentation(deck).slides:
        slides += 1
        charts += sum(getattr(shape, "has_chart", False) for shape in slide.shapes)
        for text in texts(slide.shapes):
            for match in NUMBER.finditer(text):
                scale = SCALE.get((match[3] or "").lower(), 1)
                digits = match[2].replace(",", "")
                value = float(digits) * scale
                slack = 0.501 * scale * 10 ** -len(digits.partition(".")[2])
                known = [name for name, fact in must.items() if abs(abs(fact) - value) <= slack]
                seen.update(known)
                plain = not match[1] and not match[3]
                label = plain and (value <= 12 or 1990 <= value <= 2030)
                if not known and not label and all(abs(abs(v) - value) > slack for v in may):
                    wrong.append(f"{match[0].strip()} in {text[:70]!r}")
    return {
        "right": len(seen),
        "asked": len(must),
        "missing": sorted(must.keys() - seen),
        "wrong": wrong,
        "slides": slides,
        "charts": charts,
    }


def main() -> None:
    results = []
    for file in sorted(Path(sys.argv[1]).glob("*/result.json")):
        result = json.loads(file.read_text(encoding="utf-8"))
        if result["saved"]:
            result |= score(result["brief"], file.parent / "deck.pptx")
        results.append(result)
        print(json.dumps(result, ensure_ascii=False))
    for arm in sorted({result["arm"] for result in results}):
        mine = [result for result in results if result["arm"] == arm]
        decks = [result for result in mine if result["saved"]]
        perfect = [r for r in decks if not r["missing"] and not r["wrong"]]
        print(
            f"{arm}: {len(mine)} tries, {len(decks)} decks, "
            f"{len(perfect)} with every figure right, "
            f"{sum(len(r['wrong']) for r in decks)} wrong figures, "
            f"{sum(r['runs'] for r in mine) / len(mine):.1f} runs, "
            f"{sum(r['completion_tokens'] for r in mine) / len(mine):.0f} tokens written, "
            f"{sum(r['prompt_tokens'] for r in mine) / len(mine):.0f} read, "
            f"{sum(r['seconds'] for r in mine) / len(mine):.0f} s"
        )


if __name__ == "__main__":
    main()
