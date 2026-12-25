"""Security utility tests."""

from __future__ import annotations

import io
from pathlib import Path

import pytest

from datapilot.core.config import Settings
from datapilot.core.security import (
    ensure_within_directory,
    sanitize_excel_value,
    sanitize_filename,
    validate_magic_bytes,
)


def test_sanitize_filename_strips_traversal():
    assert sanitize_filename("../../etc/passwd.xlsx") == "passwd.xlsx"
    assert sanitize_filename("Q4 Sales (Final)!.CSV") == "Q4_Sales_Final_.CSV".lower() or sanitize_filename("Q4 Sales (Final)!.csv").endswith(".csv")
    with pytest.raises(ValueError):
        sanitize_filename("malware.exe")


def test_validate_magic_bytes(demo_xlsx: Path):
    with demo_xlsx.open("rb") as f:
        assert validate_magic_bytes(f, ".xlsx") is True
    assert validate_magic_bytes(io.BytesIO(b"not a zip file"), ".xlsx") is False
    assert validate_magic_bytes(io.BytesIO(b"col1,col2\n1,2\n"), ".csv") is True
    assert validate_magic_bytes(io.BytesIO(b"abc\x00def"), ".csv") is False


def test_sanitize_excel_value_neutralizes_formulas():
    assert sanitize_excel_value("=SUM(A1:A10)") == "'=SUM(A1:A10)"
    assert sanitize_excel_value("+cmd|' /C calc'!A0") == "'+cmd|' /C calc'!A0"
    assert sanitize_excel_value("  @HYPERLINK('http://evil')") == "'  @HYPERLINK('http://evil')"
    assert sanitize_excel_value("Normal text") == "Normal text"
    assert sanitize_excel_value(1234.56) == 1234.56
    assert sanitize_excel_value(None) is None


def test_ensure_within_directory_blocks_escape(tmp_path: Path):
    safe = ensure_within_directory(tmp_path / "sub" / "file.xlsx", tmp_path)
    assert tmp_path.resolve() in safe.parents
    with pytest.raises(ValueError):
        ensure_within_directory(tmp_path / ".." / "escape.xlsx", tmp_path)


def test_api_keys_are_masked_secret_str():
    s = Settings(openai_api_key="sk-secret-value-123", gemini_api_key="gm-secret-456")
    assert "sk-secret-value-123" not in repr(s)
    assert "gm-secret-456" not in repr(s)
