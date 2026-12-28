"""Making saved files repeatable, so the same script and data give the same content."""

from __future__ import annotations

import hashlib
import io
import re
import zipfile

_EPOCH = (1980, 1, 1, 0, 0, 0)
_STAMP = re.compile(rb"\d{4}-\d\d-\d\dT\d\d:\d\d:\d\dZ")


def _entries(data: bytes) -> dict[str, bytes]:
    with zipfile.ZipFile(io.BytesIO(data)) as archive:
        return {name: archive.read(name) for name in sorted(archive.namelist())}


def _pack(entries: dict[str, bytes], method: int) -> bytes:
    out = io.BytesIO()
    # [Content_Types].xml goes first, as Office itself writes it
    order = sorted(entries, key=lambda name: (name != "[Content_Types].xml", name))
    with zipfile.ZipFile(out, "w", method) as archive:
        for name in order:
            info = zipfile.ZipInfo(name, _EPOCH)
            info.create_system = 0  # otherwise it differs between Windows and Linux
            info.compress_type = method
            archive.writestr(info, entries[name])
    return out.getvalue()


def normalise(data: bytes) -> bytes:
    entries = _entries(data)
    for name, content in entries.items():
        if name.endswith(".xlsx"):  # the workbook behind a chart
            book = _entries(content)
            book["docProps/core.xml"] = _STAMP.sub(
                b"2000-01-01T00:00:00Z", book["docProps/core.xml"]
            )
            # Stored, not compressed: compressed bytes vary between Python builds
            entries[name] = _pack(book, zipfile.ZIP_STORED)
    return _pack(entries, zipfile.ZIP_DEFLATED)


def content_hash(data: bytes) -> str:
    """Hash of what is inside the file, ignoring how it was compressed."""
    digest = hashlib.sha256()
    for name, content in _entries(data).items():
        digest.update(f"{name}\0{hashlib.sha256(content).hexdigest()}\n".encode())
    return digest.hexdigest()
