"""Excel-style addressing helpers: column letters, A1 cells and A1:B2 ranges (1-based)."""

from __future__ import annotations

import re
from dataclasses import dataclass

from mini_office_mcp.core.errors import InvalidReferenceError

MAX_COLUMN = 16384  # XFD
MAX_ROW = 1048576

_CELL_RE = re.compile(r"^\$?([A-Za-z]{1,3})\$?(\d+)$")
_LETTERS_RE = re.compile(r"^[A-Za-z]{1,3}$")


@dataclass(frozen=True)
class CellRef:
    row: int
    column: int

    @property
    def a1(self) -> str:
        return f"{column_letter(self.column)}{self.row}"


@dataclass(frozen=True)
class RangeRef:
    start: CellRef
    end: CellRef

    @property
    def a1(self) -> str:
        return f"{self.start.a1}:{self.end.a1}"


def column_index(letters: str) -> int:
    """``"A"`` -> 1, ``"AA"`` -> 27."""
    if not _LETTERS_RE.match(letters or ""):
        raise InvalidReferenceError(f"Invalid column letters: {letters!r}")
    index = 0
    for ch in letters.upper():
        index = index * 26 + (ord(ch) - ord("A") + 1)
    if index > MAX_COLUMN:
        raise InvalidReferenceError(f"Column {letters!r} is beyond the last Excel column (XFD)")
    return index


def column_letter(index: int) -> str:
    """1 -> ``"A"``, 27 -> ``"AA"``."""
    if not isinstance(index, int) or isinstance(index, bool) or not 1 <= index <= MAX_COLUMN:
        raise InvalidReferenceError(f"Column index must be between 1 and {MAX_COLUMN}, got {index!r}")
    letters = ""
    while index:
        index, rem = divmod(index - 1, 26)
        letters = chr(ord("A") + rem) + letters
    return letters


def is_column_letters(value: str) -> bool:
    return bool(_LETTERS_RE.match(value))


def validate_row(row: int) -> int:
    if not isinstance(row, int) or isinstance(row, bool) or not 1 <= row <= MAX_ROW:
        raise InvalidReferenceError(f"Row must be an integer between 1 and {MAX_ROW}, got {row!r}")
    return row


def parse_cell(ref: str) -> CellRef:
    """Parse ``"B3"`` (or ``"$B$3"``) into a :class:`CellRef`."""
    match = _CELL_RE.match((ref or "").strip())
    if not match:
        raise InvalidReferenceError(f"Invalid cell reference: {ref!r} (expected something like 'B3')")
    return CellRef(row=validate_row(int(match.group(2))), column=column_index(match.group(1)))


def parse_range(ref: str) -> RangeRef:
    """Parse ``"A1:C5"`` into a normalized :class:`RangeRef` (top-left to bottom-right)."""
    parts = (ref or "").strip().split(":")
    if len(parts) == 1:
        cell = parse_cell(parts[0])
        return RangeRef(cell, cell)
    if len(parts) != 2:
        raise InvalidReferenceError(f"Invalid range reference: {ref!r} (expected something like 'A1:C5')")
    a, b = parse_cell(parts[0]), parse_cell(parts[1])
    return RangeRef(
        CellRef(min(a.row, b.row), min(a.column, b.column)),
        CellRef(max(a.row, b.row), max(a.column, b.column)),
    )
