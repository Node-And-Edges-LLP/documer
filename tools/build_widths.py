"""Regenerate src/documer/widths.json from locally installed Arial.

Only advance widths (one number per character) are stored, never glyph outlines, so no
font file ships with Documer. Run: uv run --with fonttools python tools/build_widths.py
"""

import json
import sys
from pathlib import Path

from fontTools.ttLib import TTFont

RANGES = [(0x20, 0x17F), (0x370, 0x52F), (0x2010, 0x2044), (0x20A0, 0x20BF), (0x2190, 0x2265)]


def widths(path: Path) -> dict[str, int]:
    font = TTFont(path)
    cmap, hmtx, upem = font.getBestCmap(), font["hmtx"], font["head"].unitsPerEm
    return {
        chr(code): round(hmtx[cmap[code]][0] * 1000 / upem)
        for low, high in RANGES
        for code in range(low, high + 1)
        if code in cmap
    }


fonts = Path(sys.argv[1] if len(sys.argv) > 1 else "C:/Windows/Fonts")
table = {"regular": widths(fonts / "arial.ttf"), "bold": widths(fonts / "arialbd.ttf")}
target = Path(__file__).parent.parent / "src/documer/widths.json"
target.write_text(json.dumps(table, ensure_ascii=True, separators=(",", ":")), encoding="utf-8")
print({name: len(entries) for name, entries in table.items()}, target.stat().st_size, "bytes")
