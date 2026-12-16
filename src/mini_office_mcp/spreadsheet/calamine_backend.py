"""python-calamine backend: fast read-only access (.xls, .xlsb, .ods and also .xlsx/.xlsm).

Installed with the optional extra: ``uv sync --extra fast`` / ``pip install mini-office-mcp[fast]``.
"""

from __future__ import annotations

from pathlib import Path
from typing import Any

from mini_office_mcp.core.errors import NotFoundError, OfficeError, UnsupportedFormatError

_READ_ONLY_MSG = "This workbook was opened read-only (calamine backend)"


def is_available() -> bool:
    try:
        import python_calamine  # noqa: F401
    except ImportError:
        return False
    return True


class CalamineSheet:
    def __init__(self, name: str, rows: list[list[Any]]) -> None:
        self._name = name
        # calamine uses "" for empty cells; normalize to None like openpyxl.
        self._rows = [[None if v == "" else v for v in row] for row in rows]
        while self._rows and all(v is None for v in self._rows[-1]):
            self._rows.pop()
        self._max_column = max((len(r) for r in self._rows), default=0)

    @property
    def name(self) -> str:
        return self._name

    @property
    def max_row(self) -> int:
        return len(self._rows)

    @property
    def max_column(self) -> int:
        return self._max_column

    def get(self, row: int, column: int) -> Any:
        if row > len(self._rows):
            return None
        values = self._rows[row - 1]
        return values[column - 1] if column <= len(values) else None

    def set(self, row: int, column: int, value: Any) -> None:
        raise UnsupportedFormatError(_READ_ONLY_MSG)


class CalamineWorkbook:
    def __init__(self, path: Path) -> None:
        if not is_available():
            raise UnsupportedFormatError(
                f"Reading {path.suffix} files needs the optional 'python-calamine' package: "
                "install with `uv sync --extra fast` (or `pip install mini-office-mcp[fast]`)."
            )
        from python_calamine import CalamineWorkbook as _Wb

        try:
            self._wb = _Wb.from_path(str(path))
        except Exception as exc:
            raise UnsupportedFormatError(f"Could not open {path.name}: {exc}") from exc
        self._cache: dict[str, CalamineSheet] = {}

    @property
    def sheet_names(self) -> list[str]:
        return list(self._wb.sheet_names)

    @property
    def writable(self) -> bool:
        return False

    def sheet(self, name: str | None = None) -> CalamineSheet:
        names = self.sheet_names
        if not names:
            raise NotFoundError("Workbook has no sheets")
        name = names[0] if name is None else name
        if name not in names:
            raise NotFoundError(f"Sheet {name!r} not found; available: {names}")
        if name not in self._cache:
            rows = self._wb.get_sheet_by_name(name).to_python(skip_empty_area=False)
            self._cache[name] = CalamineSheet(name, rows)
        return self._cache[name]

    def add_sheet(self, name: str, index: int | None = None) -> CalamineSheet:
        raise UnsupportedFormatError(_READ_ONLY_MSG)

    def remove_sheet(self, name: str) -> None:
        raise UnsupportedFormatError(_READ_ONLY_MSG)

    def save(self, path: Path) -> None:
        raise OfficeError(_READ_ONLY_MSG)

    def close(self) -> None:
        close = getattr(self._wb, "close", None)
        if close:
            close()
