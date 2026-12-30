"""Documer: documents whose numbers trace back to your data."""

from .data import Table, load
from .document import Saved
from .errors import DocumerError, Problem
from .pdf import Pdf
from .pptx import Deck
from .proof import Report, verify
from .values import Shown, Text, Value
from .word import Word
from .xlsx import Workbook

__all__ = [
    "Deck",
    "DocumerError",
    "Pdf",
    "Problem",
    "Report",
    "Saved",
    "Shown",
    "Table",
    "Text",
    "Value",
    "Word",
    "Workbook",
    "load",
    "verify",
]
