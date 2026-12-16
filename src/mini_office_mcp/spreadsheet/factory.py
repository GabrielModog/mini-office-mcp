"""Pick the right backend for a path and open mode."""

from __future__ import annotations

from collections.abc import Iterator
from contextlib import contextmanager

from mini_office_mcp.core import paths
from mini_office_mcp.core.errors import UnsupportedFormatError
from mini_office_mcp.spreadsheet import calamine_backend
from mini_office_mcp.spreadsheet.calamine_backend import CalamineWorkbook
from mini_office_mcp.spreadsheet.openpyxl_backend import OpenpyxlWorkbook
from mini_office_mcp.spreadsheet.ports import WorkbookPort

ALL_FORMATS = paths.SPREADSHEET_WRITE | paths.SPREADSHEET_READ_ONLY


@contextmanager
def open_for_read(path: str, *, formulas: bool = False) -> Iterator[WorkbookPort]:
    """Open a workbook read-only. ``formulas=True`` returns formula text instead of cached values (xlsx/xlsm)."""
    resolved = paths.resolve(path)
    ext = paths.require_extension(resolved, ALL_FORMATS, "spreadsheet")
    wb: WorkbookPort
    if ext in paths.SPREADSHEET_READ_ONLY:
        wb = CalamineWorkbook(resolved)
    else:
        wb = OpenpyxlWorkbook.open(resolved, writable=False, formulas=formulas)
    try:
        yield wb
    finally:
        wb.close()


@contextmanager
def open_for_write(path: str, output_path: str | None = None) -> Iterator[WorkbookPort]:
    """Open a workbook for editing and save it on success (to ``output_path`` if given).

    Read-only formats (.xls/.xlsb/.ods) can be edited only when ``output_path`` is a new
    .xlsx/.xlsm file: cell values are copied into a fresh workbook (formatting is not kept).
    """
    source = paths.resolve(path)
    source_ext = paths.require_extension(source, ALL_FORMATS, "spreadsheet")
    target = paths.resolve(output_path, must_exist=False) if output_path else source
    paths.require_extension(target, paths.SPREADSHEET_WRITE, "writable spreadsheet")

    if source_ext in paths.SPREADSHEET_READ_ONLY:
        if not output_path:
            raise UnsupportedFormatError(
                f"{source.suffix} files are read-only. Pass output_path ending in .xlsx to save the edited copy."
            )
        wb: WorkbookPort = _convert(CalamineWorkbook(source))
    else:
        wb = OpenpyxlWorkbook.open(source, writable=True)
    try:
        yield wb
        target.parent.mkdir(parents=True, exist_ok=True)
        wb.save(target)
    finally:
        wb.close()


def _convert(src: CalamineWorkbook) -> OpenpyxlWorkbook:
    try:
        names = src.sheet_names
        dst = OpenpyxlWorkbook.new(names)
        for name in names:
            s, d = src.sheet(name), dst.sheet(name)
            for r in range(1, s.max_row + 1):
                for c in range(1, s.max_column + 1):
                    value = s.get(r, c)
                    if value is not None:
                        d.set(r, c, value)
        return dst
    finally:
        src.close()


def new_workbook(sheets: list[str]) -> OpenpyxlWorkbook:
    return OpenpyxlWorkbook.new(sheets)


def calamine_available() -> bool:
    return calamine_backend.is_available()


__all__ = ["open_for_read", "open_for_write", "new_workbook", "calamine_available"]
