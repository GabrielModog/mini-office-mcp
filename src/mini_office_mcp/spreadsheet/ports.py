"""Backend-agnostic interfaces the service layer depends on."""

from __future__ import annotations

from pathlib import Path
from typing import Any, Protocol


class SheetPort(Protocol):
    @property
    def name(self) -> str: ...

    @property
    def max_row(self) -> int: ...

    @property
    def max_column(self) -> int: ...

    def get(self, row: int, column: int) -> Any:
        """Value at 1-based ``row``/``column`` (``None`` when empty)."""
        ...

    def set(self, row: int, column: int, value: Any) -> None: ...


class WorkbookPort(Protocol):
    @property
    def sheet_names(self) -> list[str]: ...

    @property
    def writable(self) -> bool: ...

    def sheet(self, name: str | None = None) -> SheetPort:
        """Sheet by name; ``None`` means the active (or first) sheet."""
        ...

    def add_sheet(self, name: str, index: int | None = None) -> SheetPort: ...

    def remove_sheet(self, name: str) -> None: ...

    def save(self, path: Path) -> None: ...

    def close(self) -> None: ...
