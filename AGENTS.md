# AGENTS.md

stdio MCP server with small, composable tools to create, read and edit Word (`.docx`) and Excel (`.xlsx`)
files. Usage, client config and the tool list are in `README.md`.

## Commands

```sh
uv sync --extra fast                          # deps, including the optional calamine reader
uv run ruff check . && uv run ruff format .   # lint + format
uv run pytest                                 # maintainer runs this, see Workflow
uv run mini-office-mcp                        # stdio server
docker build -t mini-office-mcp .             # maintainer runs this, see Workflow
```

## Workflow

- **Do not run `pytest`, `docker build` or `docker run`.** Write or update the tests, then stop and say how
  to run them; the maintainer validates. Running ruff is fine.
- Do not commit or push unless asked.
- Files use LF line endings (`.gitattributes`); keep new files LF.
- Code, docstrings and docs are in English.

## Architecture

- `core/` uses the standard library only. `spreadsheet/` and `document/` import `core` plus their Office
  library, **never `mcp`**. `server/` is the only package that imports `mcp`, so the services stay usable
  as a plain library.
- Spreadsheet backends (openpyxl, calamine) sit behind `spreadsheet/ports.py` (`SheetPort`, `WorkbookPort`).
  Services reach them only through `spreadsheet/factory.py` (`open_for_read`, `open_for_write`).
- Documents go through `document/docx_backend.py` (`open_for_read`, `open_for_write`, `paragraph_at`,
  `table_at`, `move_after`, `move_before`, `set_paragraph_text`, `remove`).

## Adding or changing a tool

1. Write a plain function in `spreadsheet/service.py` or `document/service.py`:
   - the first parameter is `path: str`; functions that write also take `output_path: str | None = None`;
   - give it full type hints and a docstring. The MCP SDK builds the input schema from the signature and the
     tool **description from the docstring**, so the docstring is what the model reads;
   - return a JSON-friendly `dict`; cell values go through `core.values.to_json_value`;
   - for expected failures, raise a `core.errors` subclass (`NotFoundError`, `InvalidReferenceError`,
     `UnsupportedFormatError`, ...). `server/registry.py` turns those into readable `ToolError`s; any other
     exception reaches the model as an opaque "Error executing tool".
2. Add it to `READ_TOOLS` or `WRITE_TOOLS` in `server/spreadsheet_tools.py` or `server/document_tools.py`.
   That gives it its name prefix (`xlsx_` / `docx_`) and its read-only or destructive annotations.
3. Add tests and update the tool table in `README.md`.

Prefer small single-purpose tools over options that turn one tool into several.

## Conventions

- Spreadsheet rows and columns are **1-based**. Document paragraph, table, row and column indexes are
  **0-based**. Keep it that way.
- Resolve spreadsheet columns with `spreadsheet.service.resolve_column` (letter, index, or header name with
  `header_row`).
- Match and compare values with `core.values.matches` and `values_equal` (numbers compare numerically), not
  ad hoc `==`.
- **Every incoming path goes through `core.paths.resolve`**: it enforces `MINI_OFFICE_ROOT` and maps host
  paths under `MINI_OFFICE_HOST_ROOT`. Any path shown to the client, in results or error messages, goes
  through `core.paths.display`.
- Formats: `.xlsx`, `.xlsm` and `.docx` are read-write; `.xls`, `.xlsb` and `.ods` are read-only (calamine,
  optional extra); `.doc` is rejected with a clear error. The extension sets live in `core/paths.py`.

## Gotchas

- **The MCP SDK is 2.x.** Use `from mcp.server.mcpserver import MCPServer`; `FastMCP` no longer exists.
  `ToolError` is in `mcp.server.mcpserver.exceptions`. `ToolAnnotations` comes from `mcp_types` and has
  snake_case fields (`read_only_hint`). Most examples online are for 1.x.
- **openpyxl:** reads use `data_only=True`, which returns the cached values Excel shows. Files saved by
  openpyxl have **no cached formula results**, so a formula cell reads `None` until Excel or Sheets
  recalculates it; pass `formulas=True` to read the formula itself. Writes open with `data_only=False` so
  formulas survive the save. `.xlsm` needs `keep_vba=True`; the backend already handles it.
- openpyxl reports `max_row == 1` for an empty sheet; `OpenpyxlSheet.max_row` returns 0 in that case.
- **calamine** returns `""` for empty cells and floats for integers. `CalamineSheet` turns `""` into `None`,
  and `to_json_value` turns `5.0` into `5`.
- **python-docx:** `document.paragraphs` holds body paragraphs only, not the text inside tables. To insert at
  a position, append the new block and then `move_after` / `move_before` it. `replace_text` keeps run
  formatting only when a match sits inside a single run.
- Each tool call opens and closes its file. The server keeps no state, and concurrent writes to the same file
  are last-write-wins.

## Tests

- `tests/conftest.py` builds the `.xlsx`/`.docx` fixtures in `tmp_path`. **Don't commit binary fixtures.**
- Set `MINI_OFFICE_ROOT` / `MINI_OFFICE_HOST_ROOT` with `monkeypatch.setenv` (see `tests/test_paths.py`).
- Server tests call tools through the in-process `mcp.Client(build_server())`, with the anyio marker
  (see `tests/test_server_tools.py`).

## Docker

The image's root is `/data` (`MINI_OFFICE_ROOT`). The client mounts the host folder there and passes that
folder as `MINI_OFFICE_HOST_ROOT`. The stdio transport needs `docker run -i`, never `-t`. The `Dockerfile`
installs with `uv sync --frozen --extra fast --no-editable`, so keep `uv.lock` up to date, and check the
`Dockerfile` when dependencies or the entrypoint change.
