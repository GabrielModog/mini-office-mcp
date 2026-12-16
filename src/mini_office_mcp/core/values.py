"""Value normalization (to JSON-friendly types) and matching/comparison rules."""

from __future__ import annotations

import datetime as dt
import math
import re
from decimal import Decimal
from typing import Any, Literal

MatchMode = Literal["exact", "contains", "regex"]


def to_json_value(value: Any) -> Any:
    """Convert a cell value into something JSON can carry without losing meaning."""
    if value is None or isinstance(value, (bool, str, int)):
        return value
    if isinstance(value, float):
        if math.isnan(value) or math.isinf(value):
            return str(value)
        return int(value) if value.is_integer() else value
    if isinstance(value, Decimal):
        return to_json_value(float(value))
    if isinstance(value, (dt.datetime, dt.date, dt.time)):
        return value.isoformat()
    if isinstance(value, dt.timedelta):
        return value.total_seconds()
    return str(value)


def as_number(value: Any) -> float | int | None:
    """Return ``value`` as a number if it is one (or a numeric string), else ``None``."""
    if isinstance(value, bool) or value is None:
        return None
    if isinstance(value, (int, float)):
        return value
    if isinstance(value, Decimal):
        return float(value)
    if isinstance(value, str):
        text = value.strip()
        if "," in text and "." not in text:  # decimal comma, e.g. "10,5"
            text = text.replace(",", ".")
        try:
            number = float(text)
        except ValueError:
            return None
        if math.isnan(number) or math.isinf(number):
            return None
        return int(number) if number.is_integer() else number
    return None


def _text(value: Any, case_sensitive: bool) -> str:
    text = "" if value is None else str(to_json_value(value))
    return text if case_sensitive else text.casefold()


def matches(cell: Any, target: Any, mode: MatchMode = "exact", case_sensitive: bool = False) -> bool:
    """Does ``cell`` match ``target`` under ``mode``?

    ``exact`` compares numbers numerically (``5 == 5.0 == "5"``) and text after optional case folding.
    """
    if mode == "regex":
        flags = 0 if case_sensitive else re.IGNORECASE
        return cell is not None and re.search(str(target), str(to_json_value(cell)), flags) is not None
    if mode == "contains":
        return cell is not None and _text(target, case_sensitive) in _text(cell, case_sensitive)
    if mode != "exact":
        raise ValueError(f"Unknown match mode: {mode!r} (use 'exact', 'contains' or 'regex')")
    return values_equal(cell, target, case_sensitive=case_sensitive)


def values_equal(a: Any, b: Any, case_sensitive: bool = True, strip: bool = False) -> bool:
    """Compare two cell values: numbers numerically, everything else as text."""
    if a is None or b is None:
        return (a is None or a == "") and (b is None or b == "")
    na, nb = as_number(a), as_number(b)
    if na is not None and nb is not None:
        return math.isclose(na, nb, rel_tol=1e-9, abs_tol=1e-12)
    ta, tb = _text(a, case_sensitive), _text(b, case_sensitive)
    if strip:
        ta, tb = ta.strip(), tb.strip()
    return ta == tb
