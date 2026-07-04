# Excel MCP

An MCP (Model Context Protocol) server that lets AI clients — Claude Code, GitHub Copilot CLI, VS Code Copilot, or any MCP-capable agent — read, write, and manage Excel workbooks (`.xlsx` / `.xlsm`).

No Excel installation required: workbooks are manipulated directly via [openpyxl](https://openpyxl.readthedocs.io/).

## How it works

The server is **stateful**: open a workbook once, make many edits against the in-memory copy, then save.

```
open_workbook(path)          -> session_id
write_range(session_id, "A1", [["Name","Age"],["Ana",31]])
read_range(session_id, "Sheet1!A1:B10")
save_workbook(session_id)
close_workbook(session_id)
```

Ranges use A1 notation, optionally sheet-qualified: `A1`, `A1:C10`, `Sheet1!A1:C10`, `'My Sheet'!A1:C10`.

## Tools (Phase 1)

| Group | Tools |
|---|---|
| Workbook | `open_workbook`, `create_workbook`, `save_workbook`, `save_workbook_as`, `close_workbook`, `list_open_workbooks`, `get_workbook_info` |
| Sheets | `list_sheets`, `add_sheet`, `delete_sheet`, `rename_sheet`, `copy_sheet`, `set_active_sheet` |
| Data | `read_cell`, `write_cell`, `read_range`, `write_range`, `read_sheet`, `append_rows`, `clear_range`, `get_used_range` |
| Structure | `insert_rows`, `insert_columns`, `delete_rows`, `delete_columns` |
| Search | `find_in_workbook`, `replace_in_range` |

Roadmap: formatting/beautify (fonts, fills, borders, conditional formatting, table styles), formulas & analysis (validation, sort, filter), charts, and an optional Windows COM bridge for live-Excel control and formula recalculation.

## Setup

Requires Python 3.11+ and [uv](https://docs.astral.sh/uv/).

```sh
git clone <this-repo>
cd Excel-MCP
uv sync
```

### Claude Code

```sh
claude mcp add excel -- uv --directory C:/path/to/Excel-MCP run excel-mcp
```

### VS Code (GitHub Copilot)

Add to `.vscode/mcp.json`:

```json
{
  "servers": {
    "excel": {
      "command": "uv",
      "args": ["--directory", "C:/path/to/Excel-MCP", "run", "excel-mcp"]
    }
  }
}
```

### GitHub Copilot CLI

```sh
copilot mcp add excel -- uv --directory C:/path/to/Excel-MCP run excel-mcp
```

(Or edit its MCP config file with the same `command`/`args` shape as the VS Code block above.)

## Notes & limitations

- Formulas are **stored, not calculated** — openpyxl writes formula text; Excel evaluates it on next open. Formula recalculation arrives with the planned COM bridge.
- `read_range` caps responses at 10,000 cells and returns a `next_range` cursor for paging through big sheets.
- `close_workbook` refuses to drop unsaved changes unless `discard_changes=true`.

## Development

```sh
uv run pytest          # test suite
uv run mcp dev src/excel_mcp/server.py   # MCP Inspector
```
