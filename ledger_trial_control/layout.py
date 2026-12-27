"""Position of the months in the Control and Income Statement sheets, which share the same columns."""

from __future__ import annotations

HEADER_ROW, FIRST_ROW = 6, 7
PCT_CELL, VALUE_CELL = "$D$3", "$E$3"      # month columns: a Δ % column can be hidden
COL_TOTAL, COL_NOTES = 27, 28


def month_col(month: int) -> int:
    """D = January, E = February, G = March, I = April ..."""
    return 4 if month == 1 else 2 * month + 1


def delta_col(month: int) -> int:
    """The Δ % of a month sits right after it (February on)."""
    return month_col(month) + 1
