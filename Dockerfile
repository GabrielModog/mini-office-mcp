# syntax=docker/dockerfile:1
#
# mini-office-mcp as a stdio MCP server in a container.
#
#   docker build -t mini-office-mcp .
#   docker run -i --rm \
#     -v "C:/Users/me/Documents:/data" \
#     -e MINI_OFFICE_HOST_ROOT="C:/Users/me/Documents" \
#     mini-office-mcp
#
# Only the folder mounted at /data is visible. MINI_OFFICE_HOST_ROOT lets the client keep using
# host paths: they are mapped to /data on the way in and back to host paths on the way out.

ARG PYTHON_VERSION=3.12

# ---------------------------------------------------------------- builder: resolve deps with uv
FROM python:${PYTHON_VERSION}-slim AS builder

COPY --from=ghcr.io/astral-sh/uv:0.13 /uv /uvx /bin/

ENV UV_COMPILE_BYTECODE=1 \
    UV_LINK_MODE=copy \
    UV_PYTHON_DOWNLOADS=0

WORKDIR /app

# Dependencies first, so code changes don't invalidate this layer.
COPY pyproject.toml uv.lock README.md ./
RUN --mount=type=cache,target=/root/.cache/uv \
    uv sync --frozen --no-dev --extra fast --no-install-project

# Then the project itself, installed into the venv (not editable, so src/ isn't needed at runtime).
COPY src ./src
RUN --mount=type=cache,target=/root/.cache/uv \
    uv sync --frozen --no-dev --extra fast --no-editable

# ---------------------------------------------------------------- runtime: venv only, non-root
FROM python:${PYTHON_VERSION}-slim AS runtime

LABEL org.opencontainers.image.title="mini-office-mcp" \
      org.opencontainers.image.description="MCP server to create, read and edit Word (.docx) and Excel (.xlsx) files" \
      org.opencontainers.image.licenses="UNLICENSED"

RUN groupadd --gid 1000 app \
 && useradd --uid 1000 --gid app --no-create-home --shell /usr/sbin/nologin app \
 && mkdir /data \
 && chown app:app /data

COPY --from=builder --chown=app:app /app/.venv /app/.venv

ENV PATH="/app/.venv/bin:${PATH}" \
    PYTHONUNBUFFERED=1 \
    PYTHONDONTWRITEBYTECODE=1 \
    MINI_OFFICE_ROOT=/data

WORKDIR /data
USER app

# stdio transport: run with `docker run -i` (keep stdin open), never with -t.
ENTRYPOINT ["mini-office-mcp"]
