# mini-office-mcp

MCP server (stdio) with small, composable tools to **create, read and edit** Word documents and Excel
spreadsheets locally. Each tool does one thing, so the client can chain them into its own workflows.

Files are standard OOXML (`.docx` / `.xlsx`) and also open in **Google Docs / Google Sheets**.

| Format | Read | Write | Notes |
|---|---|---|---|
| `.xlsx`, `.xlsm` | ✅ | ✅ | openpyxl; formulas and VBA (`.xlsm`) kept on save |
| `.xls`, `.xlsb`, `.ods` | ✅ | ➖ | needs the `fast` extra (python-calamine); edits can be saved as a new `.xlsx` via `output_path` |
| `.docx` | ✅ | ✅ | python-docx |
| `.doc` | ❌ | ❌ | legacy binary format: save it as `.docx` first |

## Install

Requires [uv](https://docs.astral.sh/uv/) (Python 3.12 is installed by uv if needed).

```sh
uv sync                 # core
uv sync --extra fast    # + .xls/.xlsb/.ods reading (python-calamine)
```

Run it:

```sh
uv run mini-office-mcp          # or: uv run python -m mini_office_mcp
```

## Configure in a client

Claude Desktop (`claude_desktop_config.json`) or any MCP client that launches stdio servers:

```json
{
  "mcpServers": {
    "mini-office": {
      "command": "uv",
      "args": ["--directory", "C:/path/to/mini-office-mcp", "run", "mini-office-mcp"],
      "env": { "MINI_OFFICE_ROOT": "C:/Users/me/Documents" }
    }
  }
}
```

Claude Code:

```sh
claude mcp add mini-office -- uv --directory /path/to/mini-office-mcp run mini-office-mcp
```

`MINI_OFFICE_ROOT` (optional) restricts every read and write to that folder; relative paths are resolved
against it. Without it, any path the process can access is allowed.

## Docker

The image runs the same stdio server, with the `fast` extra included, as a non-root user. It sees only
the host folder you mount at `/data`; files are read and written there directly, so they stay on the host
after the container exits.

```sh
docker build -t mini-office-mcp .
```

Client config (Claude Desktop):

```json
{
  "mcpServers": {
    "mini-office": {
      "command": "docker",
      "args": [
        "run", "-i", "--rm",
        "-v", "C:/Users/me/Documents:/data",
        "-e", "MINI_OFFICE_HOST_ROOT=C:/Users/me/Documents",
        "mini-office-mcp"
      ]
    }
  }
}
```

Claude Code:

```sh
claude mcp add mini-office -- docker run -i --rm -v "C:/Users/me/Documents:/data" -e "MINI_OFFICE_HOST_ROOT=C:/Users/me/Documents" mini-office-mcp
```

`MINI_OFFICE_HOST_ROOT` is the host folder that is mounted at `/data` (`MINI_OFFICE_ROOT`, set in the
image). With it, the model can keep using host paths: `C:\Users\me\Documents\sales.xlsx` is read as
`/data/sales.xlsx`, and paths in results and errors are shown as host paths again. Relative paths
(`sales.xlsx`) work too. Any other drive path is rejected with a clear error.

Notes:
- Use `-i` (stdin must stay open for stdio) and never `-t`.
- Docker Desktop must be running on Windows/macOS. Each client session starts a container (~1–2 s).
- On Linux, add `--user "$(id -u):$(id -g)"` so new files are owned by you rather than uid 1000.
- To expose more than one folder, mount it under `/data` (e.g. `-v D:/reports:/data/reports`); only
  the `MINI_OFFICE_HOST_ROOT` folder gets host-path translation.

## Conventions

**Spreadsheets (`xlsx_*`)**
- Rows and columns are **1-based**, like Excel.
- `column` accepts a letter (`"C"`), an index (`3`) or — when `header_row` is given — a header name
  (`"Total"`, case-insensitive).
- `sheet` is optional (default: active/first sheet).
- Reads return the values Excel last calculated; pass `formulas: true` to get formula text instead.
  Files written by this server have no cached results for formulas until opened in Excel/Sheets.
- Strings starting with `=` are written as formulas.

**Documents (`docx_*`)**
- Paragraph, table, row and column indexes are **0-based**. Paragraph indexes count body paragraphs only.

**Both**
- Write tools save in place, or to `output_path` if given.
- `create_*` refuses to overwrite unless `overwrite: true`.
- Errors come back as readable tool errors (file not found, sheet missing, bad reference…).

## Tools

### Spreadsheet

| Tool | What it does |
|---|---|
| `xlsx_create_workbook` | New workbook with given sheet names |
| `xlsx_list_sheets` | Sheet names |
| `xlsx_get_sheet_info` | Used size, dimension and header values |
| `xlsx_add_sheet` / `xlsx_delete_sheet` | Manage sheets |
| `xlsx_read_cell` | One cell (`cell: "B3"` or `row` + `column`) |
| `xlsx_read_row` | A row (optionally as a `{header: value}` record) |
| `xlsx_read_column` | A column, optionally limited to a row span |
| `xlsx_read_range` | A rectangle such as `A1:C10` |
| `xlsx_find_rows` | Rows whose cell in a column matches a value (`exact` / `contains` / `regex`) |
| `xlsx_find_cells` | Every cell in the sheet that matches a value |
| `xlsx_compare_cells` | Is cell A equal to cell B (sheets may differ; numbers compared numerically) |
| `xlsx_sum_column` | Sum a column with `skip_rows`, `step`, `exclude_rows`, row span |
| `xlsx_write_cell` | Write one cell |
| `xlsx_write_row` / `xlsx_append_row` | Write a list of values into a row / after the last row |
| `xlsx_find_and_write` | Find row(s) by a column value and write into another column |

### Document

| Tool | What it does |
|---|---|
| `docx_create_document` | New document with optional title and paragraphs |
| `docx_read_document` | Full text plus paragraph/table counts |
| `docx_list_paragraphs` / `docx_read_paragraph` | Paragraphs with index, style and text |
| `docx_find_text` | Paragraphs and table cells matching text |
| `docx_append_paragraph` / `docx_add_heading` | Add at the end |
| `docx_insert_paragraph` | Insert before/after a paragraph |
| `docx_update_paragraph` / `docx_delete_paragraph` | Edit or remove a paragraph |
| `docx_replace_text` | Find & replace (keeps formatting when the match sits in one run) |
| `docx_list_tables` / `docx_read_table` / `docx_read_table_cell` | Read tables |
| `docx_write_table_cell` | Write a table cell |
| `docx_add_table` | Add a table at the end or after a paragraph |

### Example: "sum the Qty column, skipping the header"

```json
{ "tool": "xlsx_sum_column", "arguments": { "path": "sales.xlsx", "column": "B", "skip_rows": 1 } }
```
```json
{ "column": "B", "sum": 24, "count": 4, "first_row": 2, "last_row": 6, "non_numeric_rows": [6] }
```

## Architecture

```
src/mini_office_mcp/
  core/          addressing (A1, columns), values (JSON + matching), paths, errors — no dependencies
  spreadsheet/   ports (Protocols) → openpyxl / calamine backends → factory → service (the tools)
  document/      python-docx backend → service (the tools)
  server/        MCP layer: registers service functions as tools, maps errors
```

Only `server/` imports MCP. `spreadsheet.service` and `document.service` are plain functions and can be
used as a library:

```python
from mini_office_mcp.spreadsheet import service as xlsx

xlsx.find_and_write("sales.xlsx", "Product", "Cherry", "Status", "done", header_row=1)
```

Adding a tool: write a function in a `service.py`, then add it to the list in
`server/spreadsheet_tools.py` or `server/document_tools.py`.

## Development

```sh
uv sync --extra fast
uv run pytest
uv run ruff check . && uv run ruff format .
uv run mcp dev src/mini_office_mcp/server/app.py   # MCP Inspector
```
