"""Spreadsheet operations. Small, composable functions that take a file path and return JSON-friendly data.

Conventions:
- Rows and columns are 1-based, like Excel.
- ``column`` accepts a letter (``"C"``), a 1-based index (``3``) or, when ``header_row`` is given,
  the header text in that row (``"Total"``; case-insensitive). With ``header_row`` set, header
  names win over letters.
- ``sheet`` is a sheet name; ``None`` means the active/first sheet.
- Write operations save the file in place, or to ``output_path`` when given.
"""

from __future__ import annotations

import math
from typing import Any

from mini_office_mcp.core import paths
from mini_office_mcp.core.addressing import (
    CellRef,
    column_index,
    column_letter,
    is_column_letters,
    parse_cell,
    parse_range,
    validate_row,
)
from mini_office_mcp.core.errors import InvalidReferenceError, NotFoundError
from mini_office_mcp.core.values import MatchMode, as_number, matches, to_json_value, values_equal
from mini_office_mcp.spreadsheet import factory
from mini_office_mcp.spreadsheet.ports import SheetPort

Column = str | int


# --------------------------------------------------------------------------- helpers


def resolve_column(sheet: SheetPort, column: Column, header_row: int | None = None) -> int:
    """Turn a letter, 1-based index or header name into a 1-based column index."""
    if isinstance(column, bool):
        raise InvalidReferenceError(f"Invalid column: {column!r}")
    if isinstance(column, int):
        column_letter(column)  # validates range
        return column
    text = str(column).strip()
    if text.isdigit():
        return resolve_column(sheet, int(text), header_row)
    if header_row is not None:
        validate_row(header_row)
        wanted = text.casefold()
        for c in range(1, sheet.max_column + 1):
            value = sheet.get(header_row, c)
            if value is not None and str(to_json_value(value)).strip().casefold() == wanted:
                return c
    if is_column_letters(text):
        return column_index(text)
    where = f" in header row {header_row}" if header_row is not None else " (pass header_row to look up by name)"
    raise NotFoundError(f"Column {column!r} not found{where}")


def _cell_ref(
    sheet: SheetPort, cell: str | None, row: int | None, column: Column | None, header_row: int | None
) -> CellRef:
    if cell:
        return parse_cell(cell)
    if row is None or column is None:
        raise InvalidReferenceError("Give either cell (e.g. 'B3') or both row and column")
    return CellRef(validate_row(row), resolve_column(sheet, column, header_row))


def _row_span(sheet: SheetPort, start_row: int | None, end_row: int | None) -> range:
    start = validate_row(start_row) if start_row is not None else 1
    end = validate_row(end_row) if end_row is not None else sheet.max_row
    return range(start, end + 1)


def _cell_dict(row: int, column: int, value: Any) -> dict[str, Any]:
    return {
        "cell": f"{column_letter(column)}{row}",
        "row": row,
        "column": column_letter(column),
        "value": to_json_value(value),
    }


# --------------------------------------------------------------------------- workbook level


def create_workbook(path: str, sheets: list[str] | None = None, overwrite: bool = False) -> dict[str, Any]:
    """Create a new, empty .xlsx/.xlsm workbook with the given sheet names (default: ["Sheet1"])."""
    target = paths.resolve(path, must_exist=False)
    paths.require_extension(target, paths.SPREADSHEET_WRITE, "writable spreadsheet")
    paths.ensure_can_create(target, overwrite)
    wb = factory.new_workbook(sheets or ["Sheet1"])
    try:
        wb.save(target)
    finally:
        wb.close()
    return {"path": paths.display(target), "sheets": sheets or ["Sheet1"]}


def list_sheets(path: str) -> dict[str, Any]:
    """List the sheet names of a workbook, in order."""
    with factory.open_for_read(path) as wb:
        return {"sheets": wb.sheet_names}


def get_sheet_info(path: str, sheet: str | None = None, header_row: int | None = 1) -> dict[str, Any]:
    """Sheet name, used size (max_row, max_column, dimension) and the values of header_row (set null to skip)."""
    with factory.open_for_read(path) as wb:
        ws = wb.sheet(sheet)
        info: dict[str, Any] = {
            "sheet": ws.name,
            "max_row": ws.max_row,
            "max_column": ws.max_column,
            "dimension": f"A1:{column_letter(ws.max_column)}{ws.max_row}" if ws.max_row else None,
        }
        if header_row is not None and ws.max_row >= header_row:
            info["header"] = [to_json_value(ws.get(header_row, c)) for c in range(1, ws.max_column + 1)]
        return info


def add_sheet(path: str, name: str, index: int | None = None, output_path: str | None = None) -> dict[str, Any]:
    """Add a new empty sheet (optionally at 0-based position index)."""
    with factory.open_for_write(path, output_path) as wb:
        wb.add_sheet(name, index)
        return {"sheets": wb.sheet_names}


def delete_sheet(path: str, name: str, output_path: str | None = None) -> dict[str, Any]:
    """Delete a sheet by name (a workbook must keep at least one sheet)."""
    with factory.open_for_write(path, output_path) as wb:
        wb.remove_sheet(name)
        return {"sheets": wb.sheet_names}


# --------------------------------------------------------------------------- reading


def read_cell(
    path: str,
    cell: str | None = None,
    row: int | None = None,
    column: Column | None = None,
    sheet: str | None = None,
    header_row: int | None = None,
    formulas: bool = False,
) -> dict[str, Any]:
    """Read one cell, by A1 reference (cell="B3") or by row + column."""
    with factory.open_for_read(path, formulas=formulas) as wb:
        ws = wb.sheet(sheet)
        ref = _cell_ref(ws, cell, row, column, header_row)
        return _cell_dict(ref.row, ref.column, ws.get(ref.row, ref.column))


def read_row(
    path: str,
    row: int,
    sheet: str | None = None,
    start_column: Column | None = None,
    end_column: Column | None = None,
    header_row: int | None = None,
    formulas: bool = False,
) -> dict[str, Any]:
    """Read the values of one row. With header_row, also returns a {header: value} mapping."""
    validate_row(row)
    with factory.open_for_read(path, formulas=formulas) as wb:
        ws = wb.sheet(sheet)
        first = resolve_column(ws, start_column, header_row) if start_column is not None else 1
        last = resolve_column(ws, end_column, header_row) if end_column is not None else max(ws.max_column, first)
        values = [to_json_value(ws.get(row, c)) for c in range(first, last + 1)]
        result: dict[str, Any] = {"row": row, "start_column": column_letter(first), "values": values}
        if header_row is not None:
            headers = [to_json_value(ws.get(header_row, c)) for c in range(first, last + 1)]
            result["record"] = {
                str(h) if h is not None else column_letter(first + i): v
                for i, (h, v) in enumerate(zip(headers, values, strict=True))
            }
        return result


def read_column(
    path: str,
    column: Column,
    sheet: str | None = None,
    start_row: int | None = None,
    end_row: int | None = None,
    header_row: int | None = None,
    formulas: bool = False,
) -> dict[str, Any]:
    """Read the values of one column (optionally limited to start_row..end_row)."""
    with factory.open_for_read(path, formulas=formulas) as wb:
        ws = wb.sheet(sheet)
        c = resolve_column(ws, column, header_row)
        if start_row is None and header_row is not None:
            start_row = header_row + 1
        rows = _row_span(ws, start_row, end_row)
        return {
            "column": column_letter(c),
            "start_row": rows.start,
            "values": [to_json_value(ws.get(r, c)) for r in rows],
        }


def read_range(path: str, range_ref: str, sheet: str | None = None, formulas: bool = False) -> dict[str, Any]:
    """Read a rectangular range such as "A1:C10" as a list of rows."""
    rng = parse_range(range_ref)
    with factory.open_for_read(path, formulas=formulas) as wb:
        ws = wb.sheet(sheet)
        rows = [
            [to_json_value(ws.get(r, c)) for c in range(rng.start.column, rng.end.column + 1)]
            for r in range(rng.start.row, rng.end.row + 1)
        ]
        return {"range": rng.a1, "rows": rows}


def find_rows(
    path: str,
    column: Column,
    value: Any,
    sheet: str | None = None,
    match: MatchMode = "exact",
    case_sensitive: bool = False,
    header_row: int | None = None,
    start_row: int | None = None,
    limit: int | None = None,
) -> dict[str, Any]:
    """Find the row numbers whose cell in `column` matches `value` (match: exact | contains | regex)."""
    with factory.open_for_read(path) as wb:
        ws = wb.sheet(sheet)
        c = resolve_column(ws, column, header_row)
        if start_row is None and header_row is not None:
            start_row = header_row + 1
        found = []
        for r in _row_span(ws, start_row, None):
            if matches(ws.get(r, c), value, match, case_sensitive):
                found.append(r)
                if limit and len(found) >= limit:
                    break
        return {"column": column_letter(c), "rows": found}


def find_cells(
    path: str,
    value: Any,
    sheet: str | None = None,
    match: MatchMode = "exact",
    case_sensitive: bool = False,
    limit: int | None = 100,
) -> dict[str, Any]:
    """Search the whole sheet for cells matching `value`; returns their positions and values."""
    with factory.open_for_read(path) as wb:
        ws = wb.sheet(sheet)
        found = []
        for r in range(1, ws.max_row + 1):
            for c in range(1, ws.max_column + 1):
                cell_value = ws.get(r, c)
                if cell_value is not None and matches(cell_value, value, match, case_sensitive):
                    found.append(_cell_dict(r, c, cell_value))
                    if limit and len(found) >= limit:
                        return {"cells": found, "truncated": True}
        return {"cells": found, "truncated": False}


def compare_cells(
    path: str,
    cell_a: str,
    cell_b: str,
    sheet_a: str | None = None,
    sheet_b: str | None = None,
    case_sensitive: bool = True,
    strip: bool = False,
) -> dict[str, Any]:
    """Check whether two cells hold equal values (numbers compared numerically; sheets may differ)."""
    a, b = parse_cell(cell_a), parse_cell(cell_b)
    with factory.open_for_read(path) as wb:
        va = wb.sheet(sheet_a).get(a.row, a.column)
        vb = wb.sheet(sheet_b if sheet_b is not None else sheet_a).get(b.row, b.column)
        return {
            "equal": values_equal(va, vb, case_sensitive=case_sensitive, strip=strip),
            "a": {"cell": a.a1, "value": to_json_value(va)},
            "b": {"cell": b.a1, "value": to_json_value(vb)},
        }


def sum_column(
    path: str,
    column: Column,
    sheet: str | None = None,
    start_row: int | None = None,
    end_row: int | None = None,
    skip_rows: int = 0,
    step: int = 1,
    exclude_rows: list[int] | None = None,
    header_row: int | None = None,
    parse_numeric_text: bool = False,
) -> dict[str, Any]:
    """Sum a column. skip_rows skips the first N rows of the span (e.g. headers); step=N sums every Nth row;
    exclude_rows lists rows to leave out. Non-numeric cells are ignored and reported."""
    if skip_rows < 0:
        raise InvalidReferenceError("skip_rows must be >= 0")
    if step < 1:
        raise InvalidReferenceError("step must be >= 1")
    excluded = set(exclude_rows or [])
    with factory.open_for_read(path) as wb:
        ws = wb.sheet(sheet)
        c = resolve_column(ws, column, header_row)
        if start_row is None and header_row is not None:
            start_row = header_row + 1
        span = _row_span(ws, start_row, end_row)
        rows = range(span.start + skip_rows, span.stop, step)
        total: float = 0
        counted: list[int] = []
        non_numeric: list[int] = []
        for r in rows:
            if r in excluded:
                continue
            value = ws.get(r, c)
            if value is None:
                continue
            number = (
                as_number(value)
                if parse_numeric_text
                else (value if isinstance(value, (int, float)) and not isinstance(value, bool) else None)
            )
            if number is None or (isinstance(number, float) and math.isnan(number)):
                non_numeric.append(r)
                continue
            total += number
            counted.append(r)
        return {
            "column": column_letter(c),
            "sum": to_json_value(float(total)),
            "count": len(counted),
            "first_row": rows.start,
            "last_row": rows[-1] if len(rows) else None,
            "non_numeric_rows": non_numeric,
        }


# --------------------------------------------------------------------------- writing


def write_cell(
    path: str,
    value: Any,
    cell: str | None = None,
    row: int | None = None,
    column: Column | None = None,
    sheet: str | None = None,
    header_row: int | None = None,
    output_path: str | None = None,
) -> dict[str, Any]:
    """Write a value into one cell (cell="B3" or row + column). Strings starting with "=" are formulas."""
    with factory.open_for_write(path, output_path) as wb:
        ws = wb.sheet(sheet)
        ref = _cell_ref(ws, cell, row, column, header_row)
        previous = ws.get(ref.row, ref.column)
        ws.set(ref.row, ref.column, value)
        return {**_cell_dict(ref.row, ref.column, value), "previous": to_json_value(previous)}


def write_row(
    path: str,
    row: int,
    values: list[Any],
    sheet: str | None = None,
    start_column: Column = 1,
    header_row: int | None = None,
    output_path: str | None = None,
) -> dict[str, Any]:
    """Write a list of values into a row, starting at start_column (overwrites those cells)."""
    validate_row(row)
    with factory.open_for_write(path, output_path) as wb:
        ws = wb.sheet(sheet)
        first = resolve_column(ws, start_column, header_row)
        for i, value in enumerate(values):
            ws.set(row, first + i, value)
        return {"row": row, "start_column": column_letter(first), "written": len(values)}


def append_row(
    path: str, values: list[Any], sheet: str | None = None, output_path: str | None = None
) -> dict[str, Any]:
    """Append a row of values after the last used row."""
    with factory.open_for_write(path, output_path) as wb:
        ws = wb.sheet(sheet)
        row = ws.max_row + 1
        for i, value in enumerate(values):
            ws.set(row, 1 + i, value)
        return {"row": row, "written": len(values)}


def find_and_write(
    path: str,
    match_column: Column,
    match_value: Any,
    target_column: Column,
    value: Any,
    sheet: str | None = None,
    match: MatchMode = "exact",
    case_sensitive: bool = False,
    header_row: int | None = None,
    first_only: bool = True,
    output_path: str | None = None,
) -> dict[str, Any]:
    """Find rows where match_column matches match_value and write `value` into target_column of those rows."""
    with factory.open_for_write(path, output_path) as wb:
        ws = wb.sheet(sheet)
        mc = resolve_column(ws, match_column, header_row)
        tc = resolve_column(ws, target_column, header_row)
        start = header_row + 1 if header_row is not None else 1
        updated = []
        for r in range(start, ws.max_row + 1):
            if matches(ws.get(r, mc), match_value, match, case_sensitive):
                previous = ws.get(r, tc)
                ws.set(r, tc, value)
                updated.append({**_cell_dict(r, tc, value), "previous": to_json_value(previous)})
                if first_only:
                    break
        if not updated:
            raise NotFoundError(f"No row where column {column_letter(mc)} matches {match_value!r}; nothing written")
        return {"updated": updated}
