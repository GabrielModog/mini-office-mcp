"""openpyxl backend: full read/write support for .xlsx and .xlsm."""

from __future__ import annotations

from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.workbook.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet

from mini_office_mcp.core.errors import NotFoundError, OfficeError, UnsupportedFormatError


class OpenpyxlSheet:
    def __init__(self, ws: Worksheet) -> None:
        self._ws = ws

    @property
    def name(self) -> str:
        return self._ws.title

    @property
    def max_row(self) -> int:
        # openpyxl reports 1 for an empty sheet; report 0 so callers can tell.
        if self._ws.max_row == 1 and self._ws.max_column == 1 and self._ws.cell(1, 1).value is None:
            return 0
        return self._ws.max_row

    @property
    def max_column(self) -> int:
        return 0 if self.max_row == 0 else self._ws.max_column

    def get(self, row: int, column: int) -> Any:
        return self._ws.cell(row=row, column=column).value

    def set(self, row: int, column: int, value: Any) -> None:
        self._ws.cell(row=row, column=column, value=value)


class OpenpyxlWorkbook:
    def __init__(self, wb: Workbook, writable: bool) -> None:
        self._wb = wb
        self._writable = writable

    @classmethod
    def open(cls, path: Path, *, writable: bool, formulas: bool = False) -> OpenpyxlWorkbook:
        keep_vba = path.suffix.lower() == ".xlsm"
        try:
            # Reading: cached values (what Excel shows) unless formulas are asked for.
            # Writing: keep formulas so saving does not replace them with values.
            wb = openpyxl.load_workbook(path, data_only=not (writable or formulas), keep_vba=keep_vba)
        except Exception as exc:  # openpyxl raises many types for corrupt/unsupported files
            raise UnsupportedFormatError(f"Could not open {path.name} as an Excel workbook: {exc}") from exc
        return cls(wb, writable)

    @classmethod
    def new(cls, sheets: list[str]) -> OpenpyxlWorkbook:
        wb = openpyxl.Workbook()
        names = sheets or ["Sheet1"]
        wb.active.title = names[0]
        for name in names[1:]:
            wb.create_sheet(title=name)
        return cls(wb, writable=True)

    @property
    def sheet_names(self) -> list[str]:
        return list(self._wb.sheetnames)

    @property
    def writable(self) -> bool:
        return self._writable

    def sheet(self, name: str | None = None) -> OpenpyxlSheet:
        if name is None:
            return OpenpyxlSheet(self._wb.active or self._wb.worksheets[0])
        if name not in self._wb.sheetnames:
            raise NotFoundError(f"Sheet {name!r} not found; available: {self._wb.sheetnames}")
        ws = self._wb[name]
        if not isinstance(ws, Worksheet):
            raise UnsupportedFormatError(f"Sheet {name!r} is a chartsheet, not a worksheet")
        return OpenpyxlSheet(ws)

    def add_sheet(self, name: str, index: int | None = None) -> OpenpyxlSheet:
        if name in self._wb.sheetnames:
            raise OfficeError(f"Sheet {name!r} already exists")
        return OpenpyxlSheet(self._wb.create_sheet(title=name, index=index))

    def remove_sheet(self, name: str) -> None:
        if name not in self._wb.sheetnames:
            raise NotFoundError(f"Sheet {name!r} not found; available: {self._wb.sheetnames}")
        if len(self._wb.sheetnames) == 1:
            raise OfficeError("Cannot delete the only sheet of a workbook")
        del self._wb[name]

    def save(self, path: Path) -> None:
        self._wb.save(path)

    def close(self) -> None:
        self._wb.close()
