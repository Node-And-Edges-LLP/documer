"""Score trial decks: the target is a valid deck within 3 script runs on 8 of 10 briefs.

Valid means it opens, `documer verify` passes, and it states every required fact.

uv run python bench/trials/score.py TRIALS_FOLDER
"""

import json
import re
import sys
from pathlib import Path

from pptx import Presentation

sys.path.insert(0, str(Path(__file__).parent.parent))
from score import NUMBER, SCALE, texts  # noqa: E402

from documer import verify  # noqa: E402


def stated(fact: float, text: str) -> bool:
    for match in NUMBER.finditer(text):
        scale = SCALE.get((match[3] or "").lower(), 1)
        digits = match[2].replace(",", "")
        slack = 0.501 * scale * 10 ** -len(digits.partition(".")[2])
        if abs(abs(fact) - float(digits) * scale) <= slack:
            return True
    return False


def score(folder: Path, facts: dict[str, float]) -> dict:
    log = folder / "runs.jsonl"
    runs = [json.loads(line) for line in log.read_text().splitlines()] if log.exists() else []
    helped = [r["command"] for r in runs if r["command"][:2] == ["-m", "documer"]]
    scripts = [r for r in runs if r["documer"] and r["command"][:2] != ["-m", "documer"]]
    scripts = [r for r in scripts if not re.search(r"documer(\.exe)?$", r["command"][0])]
    first = next((i for i, run in enumerate(scripts, 1) if run["deck"]), None)
    result = {"runs_to_first_deck": first, "runs": len(scripts), "help": len(helped)}
    deck = folder / "deck.pptx"
    if not deck.exists():
        return result | {"valid": False, "why": "no deck"}
    slides = Presentation(deck).slides
    text = [t.replace("\u2212", "-").replace("€", "$") for s in slides for t in texts(s.shapes)]
    missing = [name for name, fact in facts.items() if not any(stated(fact, t) for t in text)]
    report = verify(deck)
    proof = json.loads(deck.with_suffix(".proof.json").read_text(encoding="utf-8"))
    return result | {
        "slides": len(slides),
        "missing": missing,
        "verify": report.ok,
        "allowed": [a["text"] for a in proof["allowed"]],
        "warnings": proof["warnings"],
        "valid": report.ok and not missing,
    }


def main() -> None:
    folder = Path(sys.argv[1])
    facts = json.loads((folder / "facts.json").read_text(encoding="utf-8"))
    results = {name: score(folder / name, wanted) for name, wanted in facts.items()}
    for name, result in results.items():
        print(name, json.dumps(result, ensure_ascii=False))
    passed = sum(r["valid"] and r["runs_to_first_deck"] <= 3 for r in results.values())
    print(f"Passed: {passed} of {len(results)} (needs 8)")


if __name__ == "__main__":
    main()
