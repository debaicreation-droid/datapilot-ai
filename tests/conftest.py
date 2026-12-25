"""Shared pytest fixtures."""

from __future__ import annotations

from pathlib import Path

import pytest

from sample_data.generate_sample import generate_demo_workbook


@pytest.fixture()
def demo_xlsx(tmp_path: Path) -> Path:
    return generate_demo_workbook(tmp_path / "demo_sales.xlsx")


@pytest.fixture()
def minimal_csv(tmp_path: Path) -> Path:
    csv_path = tmp_path / "minimal.csv"
    csv_path.write_text(
        "Item,Note,Score\nAlpha,good,10\nBeta,fair,20\nGamma,high,30\n",
        encoding="utf-8",
    )
    return csv_path
