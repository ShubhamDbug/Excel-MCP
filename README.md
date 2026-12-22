# Excel MCP Next

See the [tool reference](docs/TOOLS.md) for all 84 calls, example arguments, response fields, defaults and recovery instructions. [Registry QA](docs/REGISTRY-QA.md) explains the checks and how to repeat them.

Local stdio MCP server for Excel workbooks. It keeps the original file-based tools for workbook creation, reading, formatting, formulas, charts, validation, search, images, PDF export and macros. It adds reversible edits and direct live editing of workbooks already open in Microsoft Excel on Windows.

See [Adding a tool](CONTRIBUTING.md), [agent instructions](AGENTS.md) and the [final schema QA results](docs/FINAL-QA.md).

## Workflows

**File editing:** `open_workbook(path)` (or `create_workbook(path)`) → use tools with the returned `session_id` → `save_workbook(session_id)` → `close_workbook(session_id)`. Every successful editing call records an undo point. Use `undo_change`, `redo_change`, or `history_status`. History holds up to 20 changes per session and is lost when the server stops. Undo after a save restores the earlier file contents where the file previously existed.

**Live editing:** Open the workbook in desktop Excel, then `live_connect(path)` → `live_read_range` / `live_write_range` with `connection_id` → `live_undo` / `live_redo` → `live_disconnect`. Live writes appear immediately in Excel. Excel controls saving. Live undo covers writes made through `live_write_range`; it stops if the target cells changed afterward. History holds 20 steps and is lost when the server stops. Live editing requires Windows, desktop Excel, and pywin32.

Do not use file editing and live editing on the same workbook at the same time. Use one workflow per workbook to avoid stale copies.

## Setup

Requires Python 3.11+ and `uv`.

```powershell
cd C:\Projects\Excel-MCP-Next
uv sync --extra com
uv run --extra com excel-mcp-next
```

To register with Codex, add this to `~/.codex\config.toml` and restart Codex:

```toml
[mcp_servers.excel_next]
command = "uv"
args = ["--directory", "C:/Projects/Excel-MCP-Next", "run", "--extra", "com", "excel-mcp-next"]
```

If the excel_next entry already exists, restart the client to reload the tool descriptions. Avoid duplicate entries.

## Deployment settings

Replace the example project path with the installed directory. The default profile exposes 84 tools. New .xlsx files are supported. For macros open an existing .xlsm. VBA execution is disabled by default. See [security settings](SECURITY.md).

```toml
[mcp_servers.excel_next.env]
EXCEL_MCP_PROFILE = "essential"
EXCEL_MCP_ROOTS = "C:/Projects/Reports"
```

| Profile | Access |
|---|---|
| readonly | Inspect file sessions and close them |
| essential | Workbook and cell edits, basic formatting and undo |
| analysis | Essential tools plus analysis, charts, recalculation and data export |
| live | Seven tools for workbooks open in desktop Excel |
| full | All tools, subject to the separate macro permission |

The server serializes MCP calls per process. Standard file saves stage data in the destination directory and check the previous content before replacement. A conflict requires reopening the latest file or saving to an unused path. History retains up to 20 changes and trims older entries above 64 MiB per session. The latest entry is retained even when larger. Close sessions to release history.

## Next milestones

1. Add live formatting, sheet operations, and tables, each with a reversible change record.
2. Persist history across server restarts with space limits and recovery after crashes.
3. Add a dry-run preview for bulk edits.
4. Add structured error codes for invalid ranges, protected sheets, and locked files.
5. Add pivot table support and richer chart styling.

## Current limits

File editing uses openpyxl, which may simplify some existing Excel chart formatting when saving. File-based undo snapshots a whole workbook, so large workbooks may use substantial memory. Live editing currently supports reading and writing ranges; other tools operate on file sessions. Native Excel Undo is separate from this MCP's history.
