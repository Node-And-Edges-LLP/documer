"""Problems are written for agents: where it is, what is wrong, and what to do about it."""

from __future__ import annotations

from collections.abc import Sequence
from dataclasses import dataclass


@dataclass(frozen=True)
class Problem:
    code: str
    where: str
    found: str
    fix: str
    level: str = "error"  # "error" blocks saving, "warning" is only reported

    def __str__(self) -> str:
        return f'{self.level}: {self.where}: {self.code} "{self.found}". {self.fix}'


class DocumerError(Exception):
    """Raised by save(). Lists every problem at once, so one rerun can fix them all."""

    def __init__(self, problems: Sequence[Problem]):
        self.problems = list(problems)
        lines = "\n".join(f"  {p}" for p in self.problems)
        code = self.problems[0].code if self.problems else "errors"
        more = f"\n  More: python -m documer help {code}"
        super().__init__(f"{len(self.problems)} problem(s), nothing was saved\n{lines}{more}")
