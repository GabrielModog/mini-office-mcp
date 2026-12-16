"""File path resolution and format checks."""

from __future__ import annotations

import os
from pathlib import Path

from mini_office_mcp.core.errors import FileExistsError_, NotFoundError, OfficeError, UnsupportedFormatError

ROOT_ENV = "MINI_OFFICE_ROOT"

SPREADSHEET_WRITE = {".xlsx", ".xlsm"}
SPREADSHEET_READ_ONLY = {".xls", ".xlsb", ".ods"}
DOCUMENT = {".docx"}
LEGACY_DOCUMENT = {".doc"}


def allowed_root() -> Path | None:
    root = os.environ.get(ROOT_ENV)
    return Path(root).expanduser().resolve() if root else None


def resolve(path: str, *, must_exist: bool = True) -> Path:
    """Resolve ``path`` to an absolute path, enforcing ``MINI_OFFICE_ROOT`` when it is set.

    Relative paths are resolved against ``MINI_OFFICE_ROOT`` if set, else the working directory.
    """
    if not path or not str(path).strip():
        raise OfficeError("A file path is required")
    root = allowed_root()
    candidate = Path(path).expanduser()
    if not candidate.is_absolute() and root is not None:
        candidate = root / candidate
    resolved = candidate.resolve()
    if root is not None and not resolved.is_relative_to(root):
        raise OfficeError(f"Path {resolved} is outside the allowed root {root} ({ROOT_ENV})")
    if must_exist and not resolved.is_file():
        raise NotFoundError(f"File not found: {resolved}")
    return resolved


def ensure_can_create(path: Path, overwrite: bool) -> None:
    if path.exists() and not overwrite:
        raise FileExistsError_(f"File already exists: {path} (pass overwrite=true to replace it)")
    path.parent.mkdir(parents=True, exist_ok=True)


def require_extension(path: Path, allowed: set[str], kind: str) -> str:
    ext = path.suffix.lower()
    if ext in LEGACY_DOCUMENT:
        raise UnsupportedFormatError(
            f"Legacy Word format '.doc' is not supported: {path.name}. "
            "Open it in Word/Google Docs/LibreOffice and save it as .docx first."
        )
    if ext not in allowed:
        raise UnsupportedFormatError(
            f"Unsupported {kind} format '{ext or '(none)'}' for {path.name}; supported: {', '.join(sorted(allowed))}"
        )
    return ext
