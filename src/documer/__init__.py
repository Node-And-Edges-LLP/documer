"""Documer: documents whose numbers trace back to your data."""

from .data import Table, load
from .errors import DocumerError, Problem
from .pptx import Deck, Report, Saved, verify
from .values import Shown, Text, Value

__all__ = [
    "Deck",
    "DocumerError",
    "Problem",
    "Report",
    "Saved",
    "Shown",
    "Table",
    "Text",
    "Value",
    "load",
    "verify",
]
