"""File path resolution and format checks."""

from __future__ import annotations

import os
import re
from pathlib import Path

from mini_office_mcp.core.errors import FileExistsError_, NotFoundError, OfficeError, UnsupportedFormatError

ROOT_ENV = "MINI_OFFICE_ROOT"
HOST_ROOT_ENV = "MINI_OFFICE_HOST_ROOT"
_DRIVE_RE = re.compile(r"^[A-Za-z]:(/|$)")

SPREADSHEET_WRITE = {".xlsx", ".xlsm"}
SPREADSHEET_READ_ONLY = {".xls", ".xlsb", ".ods"}
DOCUMENT = {".docx"}
LEGACY_DOCUMENT = {".doc"}


def allowed_root() -> Path | None:
    root = os.environ.get(ROOT_ENV)
    return Path(root).expanduser().resolve() if root else None


def host_root() -> str | None:
    """``MINI_OFFICE_HOST_ROOT`` with forward slashes and no trailing slash.

    Set it (together with ``MINI_OFFICE_ROOT``) when running in a container: it is the host folder
    mounted at ``MINI_OFFICE_ROOT``, so host paths given by the client can be mapped inside.
    """
    raw = os.environ.get(HOST_ROOT_ENV, "").strip()
    if not raw:
        return None
    return raw.replace("\\", "/").rstrip("/") or None


def _is_windows_style(path: str) -> bool:
    return bool(_DRIVE_RE.match(path))


def to_local(path: str) -> str:
    """Map a host path under ``MINI_OFFICE_HOST_ROOT`` to the same file under ``MINI_OFFICE_ROOT``.

    Paths that are not under the host root are returned unchanged, except Windows drive paths,
    which can never be valid inside a Linux container and are rejected with a clear message.
    """
    host, root = host_root(), allowed_root()
    if host is None or root is None:
        return path
    normalized = path.strip().replace("\\", "/")
    ignore_case = _is_windows_style(host)
    a, b = (normalized.casefold(), host.casefold()) if ignore_case else (normalized, host)
    if a == b:
        return str(root)
    if a.startswith(b + "/"):
        return str(root / normalized[len(host) + 1 :])
    if _is_windows_style(normalized):
        raise OfficeError(f"Path {path} is outside the allowed folder {display(root)}")
    return path


def display(path: Path) -> str:
    """Path as the client knows it: under ``MINI_OFFICE_HOST_ROOT`` when mapped, else unchanged."""
    host, root = host_root(), allowed_root()
    if host is None or root is None:
        return str(path)
    try:
        rel = path.relative_to(root).as_posix()
    except ValueError:
        return str(path)
    sep = "\\" if "\\" in os.environ.get(HOST_ROOT_ENV, "") else "/"
    joined = host if rel == "." else f"{host}/{rel}"
    return joined.replace("/", sep)


def resolve(path: str, *, must_exist: bool = True) -> Path:
    """Resolve ``path`` to an absolute path, enforcing ``MINI_OFFICE_ROOT`` when it is set.

    Relative paths are resolved against ``MINI_OFFICE_ROOT`` if set, else the working directory.
    Host paths under ``MINI_OFFICE_HOST_ROOT`` are mapped into ``MINI_OFFICE_ROOT`` first.
    """
    if not path or not str(path).strip():
        raise OfficeError("A file path is required")
    root = allowed_root()
    candidate = Path(to_local(str(path))).expanduser()
    if not candidate.is_absolute() and root is not None:
        candidate = root / candidate
    resolved = candidate.resolve()
    if root is not None and not resolved.is_relative_to(root):
        raise OfficeError(f"Path {path} is outside the allowed folder {display(root)}")
    if must_exist and not resolved.is_file():
        raise NotFoundError(f"File not found: {display(resolved)}")
    return resolved


def ensure_can_create(path: Path, overwrite: bool) -> None:
    if path.exists() and not overwrite:
        raise FileExistsError_(f"File already exists: {display(path)} (pass overwrite=true to replace it)")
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
