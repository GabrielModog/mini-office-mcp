"""Register plain service functions as MCP tools, turning domain errors into tool errors."""

from __future__ import annotations

import functools
from collections.abc import Callable
from typing import Any

from mcp.server.mcpserver import MCPServer
from mcp.server.mcpserver.exceptions import ToolError
from mcp_types import ToolAnnotations

from mini_office_mcp.core.errors import OfficeError

READ_ONLY = ToolAnnotations(read_only_hint=True, destructive_hint=False, idempotent_hint=True, open_world_hint=False)
WRITE = ToolAnnotations(read_only_hint=False, destructive_hint=True, idempotent_hint=False, open_world_hint=False)


def as_tool(fn: Callable[..., Any]) -> Callable[..., Any]:
    """Wrap ``fn`` so anticipated errors reach the model as readable tool errors."""

    @functools.wraps(fn)
    def wrapper(*args: Any, **kwargs: Any) -> Any:
        try:
            return fn(*args, **kwargs)
        except OfficeError as exc:
            raise ToolError(str(exc)) from exc
        except (ValueError, PermissionError, OSError) as exc:
            raise ToolError(f"{type(exc).__name__}: {exc}") from exc

    return wrapper


def register(
    server: MCPServer, functions: list[Callable[..., Any]], annotations: ToolAnnotations, prefix: str = ""
) -> None:
    for fn in functions:
        server.add_tool(as_tool(fn), name=f"{prefix}{fn.__name__}", annotations=annotations)
