"""Command line: documer verify review.pptx, documer help slides"""

from __future__ import annotations

import argparse
import json
import sys
from dataclasses import asdict

from . import guide
from .proof import verify


def main(arguments: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(prog="documer", description="Tools for Documer documents")
    commands = parser.add_subparsers(dest="command", required=True)
    command = commands.add_parser(
        "verify", help="find figures changed since the document was saved"
    )
    command.add_argument(
        "file", help="a .pptx, .pdf, .docx or .xlsx file with its proof file next to it"
    )
    command.add_argument("--data", help="folder with the source files (default: the document's)")
    command.add_argument("--json", action="store_true", help="print the result as JSON")
    pages = commands.add_parser("help", help="explain a topic or an error code")
    pages.add_argument("topic", nargs="?", help=f"{', '.join(guide.TOPICS)}, or an error code")
    options = parser.parse_args(arguments)
    for stream in (sys.stdout, sys.stderr):  # old Windows consoles can't print every character
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(errors="replace")
    if options.command == "help":
        try:
            print(guide.read(options.topic))
        except ValueError as error:
            print(f"documer: {error}", file=sys.stderr)
            return 2
        return 0
    try:
        report = verify(options.file, options.data)
    except Exception as error:  # a damaged file should give a message, not a traceback
        print(f"documer: {error or type(error).__name__}", file=sys.stderr)
        return 2
    if options.json:
        problems = [asdict(problem) for problem in report.problems]
        print(json.dumps({"ok": report.ok, "figures": report.figures, "problems": problems}))
    else:
        print(report)
    return 0 if report.ok else 1


if __name__ == "__main__":
    sys.exit(main())
