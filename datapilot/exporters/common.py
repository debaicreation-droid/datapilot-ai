"""Shared DataPilot AI enterprise design tokens (Navy Blue, White, Orange)."""

from __future__ import annotations

NAVY = "#0B1F3A"
NAVY_MID = "#16325C"
NAVY_LIGHT = "#274C77"
ORANGE = "#F26419"
ORANGE_LIGHT = "#FF8C42"
WHITE = "#FFFFFF"
BG_LIGHT = "#F4F6FA"
BORDER = "#DCE3EE"
TEXT_DARK = "#102033"
TEXT_MUTED = "#5A6B82"
GREEN = "#16A34A"
AMBER = "#D97706"
RED = "#DC2626"

CHART_PALETTE = [
    NAVY,
    ORANGE,
    "#2B6CB0",
    "#38A169",
    "#805AD5",
    "#D69E2E",
    "#E53E3E",
    "#319795",
]


def hex_no_hash(color: str) -> str:
    return color.lstrip("#")
