"""The pages behind `documer help`. They ship with the package, so they match its version."""

from __future__ import annotations

import re
from difflib import get_close_matches
from pathlib import Path

PAGES = Path(__file__).parent / "help"
TOPICS = {
    "data": "loading files, filtering, calculating",
    "numbers": "formats and {placeholders}",
    "slides": "ready-made slides and charts",
    "layouts": "building a slide from blocks",
    "custom": "drawing with python-pptx",
    "pdf": "PDF reports",
    "word": "Word documents",
    "excel": "Excel workbooks",
    "errors": "what each error means, or: documer help TEXT_OVERFLOW",
}


def _page(topic: str) -> str:
    return (PAGES / f"{topic}.md").read_text(encoding="utf-8").strip()


def codes() -> dict[str, str]:
    """Every error code and its explanation."""
    parts = re.split(r"^## ([A-Z_]+)\n", _page("errors"), flags=re.M)
    return {code: text.strip() for code, text in zip(parts[1::2], parts[2::2], strict=True)}


def read(topic: str | None = None) -> str:
    """One page, one error code, or the list of topics."""
    if topic is None:
        lines = [f"  {name:<9}{about}" for name, about in TOPICS.items()]
        return "\n".join(["documer help <topic>", *lines])
    if topic.lower() in TOPICS:
        return _page(topic.lower())
    known = codes()
    if topic.upper() in known:
        return f"{topic.upper()}\n{known[topic.upper()]}"
    names = {name.lower(): name for name in (*TOPICS, *known)}
    close = [names[name] for name in get_close_matches(topic.lower(), names, 1)]
    hint = f" Did you mean {close[0]}?" if close else ""
    raise ValueError(f"no help on {topic!r}.{hint} Topics: {', '.join(TOPICS)}")
