"""Installed into a trial's environment. Logs every Python run, so nobody has to trust the agent."""

import atexit
import hashlib
import json
import sys
import time
from pathlib import Path

FOLDER = Path(sys.prefix).parent


def record() -> None:
    try:
        deck = FOLDER / "deck.pptx"
        script = Path(sys.argv[0]) if sys.argv and sys.argv[0].endswith(".py") else None
        source = script.read_text(encoding="utf-8", errors="replace") if script else ""
        entry = {
            "at": time.time(),
            "command": sys.orig_argv[1:3],
            "documer": "documer" in sys.modules or "documer" in source,
            "deck": hashlib.sha256(deck.read_bytes()).hexdigest()[:12] if deck.exists() else None,
        }
        with (FOLDER / "runs.jsonl").open("a", encoding="utf-8") as file:
            file.write(json.dumps(entry) + "\n")
    except Exception as error:
        sys.stderr.write(f"runlog: {error!r}\n")


atexit.register(record)
