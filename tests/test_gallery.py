"""Every example deck: saves cleanly, stays inside the slide, and never changes by accident.

After an intended change to how decks look: uv run python tests/test_gallery.py
"""

import importlib.util
import itertools
import json
import sys
from pathlib import Path

import pytest
from pptx import Presentation

HERE = Path(__file__).parent
GOLDEN = HERE / "golden_hashes.json"
spec = importlib.util.spec_from_file_location("gallery", HERE.parent / "examples/gallery.py")
gallery = importlib.util.module_from_spec(spec)
spec.loader.exec_module(gallery)


def digest(saved):
    return json.loads(saved.proof.read_text(encoding="utf-8"))["content_sha256"]


@pytest.mark.parametrize("name", gallery.DECKS)
def test_deck(name, tmp_path):
    saved = gallery.DECKS[name]().save(tmp_path / "d.pptx")
    assert saved.warnings == []
    deck = Presentation(saved.path)
    for number, slide in enumerate(deck.slides, 1):
        boxes = []
        for s in slide.shapes:
            assert s.left >= 0 and s.top >= 0, (number, s.name)
            assert s.left + s.width <= deck.slide_width, (number, s.name)
            assert s.top + s.height <= deck.slide_height, (number, s.name)
            boxes.append((s.name, s.left, s.top, s.left + s.width, s.top + s.height))
        if name in gallery.CUSTOM:
            continue  # the agent places these shapes itself
        slack = 2  # rounding from inches, in units of 1/12700 point
        for (a, *p), (b, *q) in itertools.combinations(boxes, 2):
            apart = (
                p[2] <= q[0] + slack or q[2] <= p[0] + slack
                or p[3] <= q[1] + slack or q[3] <= p[1] + slack
            )  # fmt: skip
            assert apart, f"slide {number}: {a} overlaps {b}"
    assert digest(saved) == json.loads(GOLDEN.read_text())[name], "see the top of this file"


def test_there_are_twenty():
    assert len(gallery.DECKS) == 20


if __name__ == "__main__":
    import tempfile

    with tempfile.TemporaryDirectory() as folder:
        path = Path(folder) / "d.pptx"
        hashes = {name: digest(make().save(path)) for name, make in gallery.DECKS.items()}
    GOLDEN.write_text(json.dumps(hashes, indent=1) + "\n", newline="\n")
    sys.exit(print(f"Wrote {len(hashes)} hashes"))
