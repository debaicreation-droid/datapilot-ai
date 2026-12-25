"""Security utilities for file validation, formula injection safety, and path protection.

Magic-byte upload validation and spreadsheet formula injection mitigation patterns
are adapted from HyperPenetrator/EAS-product (MIT License, Copyright (c) 2026 Hrishikesh)
and hardened for DataPilot AI.
"""

from __future__ import annotations

import hashlib
import re
from pathlib import Path
from typing import BinaryIO

ALLOWED_EXTENSIONS: frozenset[str] = frozenset({".xlsx", ".xls", ".csv"})
_FORMULA_PREFIXES: tuple[str, ...] = ("=", "+", "-", "@", "\t", "\r")
_SAFE_FILENAME_RE = re.compile(r"[^A-Za-z0-9._-]+")


def sanitize_filename(filename: str) -> str:
    """Strip directory traversal components and unsafe characters from a filename."""
    base = Path(filename).name.strip()
    if not base or base in {".", ".."}:
        raise ValueError("Invalid filename.")
    cleaned = _SAFE_FILENAME_RE.sub("_", base).strip("._")
    if not cleaned:
        cleaned = "uploaded_file"
    suffix = Path(base).suffix.lower()
    if suffix not in ALLOWED_EXTENSIONS:
        raise ValueError(
            f"Unsupported file extension '{suffix}'. Allowed: {', '.join(sorted(ALLOWED_EXTENSIONS))}"
        )
    stem = Path(cleaned).stem[:120] or "uploaded_file"
    return f"{stem}{suffix}"


def validate_magic_bytes(stream: BinaryIO, ext: str) -> bool:
    """Verify file contents match the declared spreadsheet extension."""
    ext = ext.lower()
    pos = stream.tell()
    try:
        header = stream.read(8)
        stream.seek(pos)
        if ext == ".xlsx":
            # OOXML archives are ZIP containers.
            return header.startswith(b"PK\x03\x04") or header.startswith(b"PK\x05\x06")
        if ext == ".xls":
            # Legacy BIFF Excel files use OLE2 compound document header.
            return header.startswith(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1")
        if ext == ".csv":
            sample = stream.read(4096)
            stream.seek(pos)
            if not sample:
                return False
            if b"\x00" in sample:
                return False
            for encoding in ("utf-8-sig", "utf-8", "latin-1"):
                try:
                    sample.decode(encoding)
                    return True
                except UnicodeDecodeError:
                    continue
            return False
        return False
    finally:
        stream.seek(pos)


def sanitize_excel_value(value: object) -> object:
    """Neutralize untrusted text values that could trigger Excel formula injection.

    Numeric, boolean, date, and None values are preserved untouched.
    """
    if isinstance(value, str) and value:
        stripped = value.lstrip(" ")
        if value[0] in _FORMULA_PREFIXES or (stripped and stripped[0] in _FORMULA_PREFIXES):
            return f"'{value}"
    return value


def ensure_within_directory(target: Path, allowed_root: Path) -> Path:
    """Ensure a resolved path resides strictly inside allowed_root (prevents traversal)."""
    root = allowed_root.resolve()
    resolved = target.resolve()
    if resolved != root and root not in resolved.parents:
        raise ValueError("Access denied: target path escapes allowed directory.")
    return resolved


def sha256_file(path: Path, chunk_size: int = 1024 * 1024) -> str:
    """Compute SHA-256 integrity hash of a file without loading it fully into RAM."""
    digest = hashlib.sha256()
    with path.open("rb") as f:
        while block := f.read(chunk_size):
            digest.update(block)
    return digest.hexdigest()
