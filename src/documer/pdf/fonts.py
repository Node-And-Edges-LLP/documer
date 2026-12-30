"""The two fonts of a PDF, and which characters they can draw."""

from __future__ import annotations

import hashlib
from dataclasses import dataclass
from pathlib import Path

from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont

# Hebrew, Arabic and the Indic and South-East Asian scripts join or reorder letters, which
# needs a layout engine. Drawing them letter by letter would give wrong text.
_JOINED = range(0x0590, 0x10A0)


@dataclass(frozen=True)
class Fonts:
    regular: str = "Helvetica"
    bold: str = "Helvetica-Bold"

    @classmethod
    def load(cls, font: str | Path | tuple[str | Path, str | Path] | None) -> Fonts:
        if font is None:
            return cls()  # built into every PDF reader, but Western characters only
        files = font if isinstance(font, tuple) else (font, font)
        return cls(*(cls._register(Path(file)) for file in files))

    @staticmethod
    def _register(file: Path) -> str:
        name = f"{file.stem}-{hashlib.sha256(file.read_bytes()).hexdigest()[:8]}"
        if name not in pdfmetrics.getRegisteredFontNames():
            pdfmetrics.registerFont(TTFont(name, str(file)))
        return name

    def width(self, text: str, size: float, bold: bool = False) -> float:
        return pdfmetrics.stringWidth(text, self.bold if bold else self.regular, size)

    def missing(self, text: str) -> str:
        """The characters of text that can't be drawn."""
        return "".join(dict.fromkeys(c for c in text if c != "\n" and not self._has(c)))

    def _has(self, char: str) -> bool:
        if ord(char) in _JOINED:
            return False
        for name in (self.regular, self.bold):
            face = pdfmetrics.getFont(name).face
            if hasattr(face, "charToGlyph"):
                if ord(char) not in face.charToGlyph:
                    return False
            else:
                try:
                    char.encode("cp1252")
                except UnicodeEncodeError:
                    return False
        return char.isprintable() or char.isspace()
