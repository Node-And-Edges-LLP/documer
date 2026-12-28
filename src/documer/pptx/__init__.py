"""Everything that knows about PowerPoint lives in this package."""

from .deck import Composed, Custom, Deck, Saved
from .verify import Report, verify

__all__ = ["Composed", "Custom", "Deck", "Report", "Saved", "verify"]
