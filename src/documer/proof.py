"""The proof file: writing it, and comparing a finished document with it later."""

from __future__ import annotations

import hashlib
import json
from dataclasses import dataclass
from pathlib import Path

from . import check
from .errors import Problem
from .package import fingerprint

VERSION = 1


@dataclass(frozen=True)
class Report:
    path: Path
    figures: int
    problems: list[Problem]

    @property
    def ok(self) -> bool:
        """True when no figure and no source file changed. Reworded text only warns."""
        return all(problem.level != "error" for problem in self.problems)

    def __str__(self) -> str:
        head = "OK" if self.ok else "CHANGED"
        lines = [f"{head}: {self.path.name}, {self.figures} figures on record"]
        return "\n".join([*lines, *(f"  {problem}" for problem in self.problems)])


def location(path: Path) -> Path:
    """Next to the document. The others keep their suffix: review.pdf.proof.json.

    Otherwise a deck and a PDF with one name would overwrite each other's proof.
    """
    if path.suffix.lower() == ".pptx":
        return path.with_suffix(".proof.json")
    return path.with_name(f"{path.name}.proof.json")


def write(path: Path, record: dict) -> Path:
    target = location(path)
    text = json.dumps(record, indent=1, ensure_ascii=False) + "\n"
    target.write_text(text, encoding="utf-8", newline="\n")
    return target


def count(record: dict) -> int:
    """How many figures a proof traces, in text and in charts."""
    return len(record["figures"]) + sum(
        value is not None
        for chart in record["charts"]
        for column in chart.get("series", {}).values()
        for value in column
    )


def compare_text(was: str, now: str, where: str) -> list[Problem]:
    """An error when any number differs, a warning when only the words do."""
    if was == now:
        return []
    # In order, so that swapping two figures counts as a change
    before, after = (
        [match[0].strip() for match in check.every_number(text)] for text in (was, now)
    )
    if before != after:
        found = f"{', '.join(before) or 'none'} became {', '.join(after) or 'none'}"
        fix = "Not from the data. Restore it, or rebuild the document."
        return [Problem("NUMBER_CHANGED", where, found, fix)]
    fix = "The numbers are the same, but read it again."
    return [Problem("TEXT_CHANGED", where, now[:60], fix, "warning")]


def _source_problems(record: dict, folders: list[Path]) -> list[Problem]:
    problems = []
    for source in record["sources"]:
        file = next((f / source["file"] for f in folders if (f / source["file"]).is_file()), None)
        if file is None:
            fix = "Pass the folder that holds it to check it too."
            problems.append(Problem("SOURCE_MISSING", "data", source["file"], fix, "warning"))
        elif hashlib.sha256(file.read_bytes()).hexdigest() != source["sha256"]:
            fix = "The data changed after the document was made. Rebuild it."
            problems.append(Problem("SOURCE_CHANGED", "data", source["file"], fix))
    return problems


def verify(path: str | Path, data: str | Path | None = None) -> Report:
    """Check a saved document against its proof file. data is the folder of source files."""
    from .pdf.verify import compare as compare_pdf
    from .pptx.verify import compare as compare_pptx
    from .word.verify import compare as compare_word
    from .xlsx.verify import compare as compare_xlsx

    path = Path(path)
    compare = {
        ".pptx": compare_pptx,
        ".pdf": compare_pdf,
        ".xlsx": compare_xlsx,
        ".docx": compare_word,
    }.get(path.suffix.lower())
    if compare is None:
        raise ValueError(f"Only .pptx, .pdf, .docx and .xlsx can be checked, not {path.name}")
    proof_path = location(path)
    if not proof_path.is_file():
        raise FileNotFoundError(f"{proof_path.name} is missing, so {path.name} can't be checked")
    record = json.loads(proof_path.read_text(encoding="utf-8"))
    if record.get("proof_version") != VERSION:
        raise ValueError(f"{proof_path.name} was made by a different version of Documer")
    folders = [Path(data)] if data is not None else [path.parent, Path.cwd()]
    problems = _source_problems(record, folders)
    content = path.read_bytes()
    if fingerprint(content) != record["content_sha256"]:
        problems += compare(content, record)
    return Report(path, count(record), problems)
