# Adding Excel MCP to your AI clients

How to register this server with GitHub Copilot (VS Code), GitHub Copilot CLI, and Claude Code — per-project or globally.

Throughout this guide, replace `C:/Users/Hp/OneDrive/Desktop/Excel-MCP` with wherever you cloned the repo. Forward slashes work fine on Windows and avoid JSON escaping headaches.

## The server command

Every client launches the same thing — a stdio process:

```
uv --directory C:/Users/Hp/OneDrive/Desktop/Excel-MCP run excel-mcp
```

`--directory` pins uv to the project no matter what folder the client runs from, so this exact command works globally by construction. Run `uv sync` once first (add `--extra com` on Windows if you want formula recalculation, PDF export, and macros via desktop Excel).

### Optional: install it as a real global command

If you'd rather not reference the project path in every client config, install the server onto your PATH:

```sh
cd C:/Users/Hp/OneDrive/Desktop/Excel-MCP
uv tool install ".[com]"        # or just "." without the Excel COM bridge
```

Now `excel-mcp` is a standalone command, and every config below can shrink to `"command": "excel-mcp"` with no args. Trade-off: the tool is a snapshot — after pulling or editing the server code, refresh it with `uv tool install ".[com]" --reinstall`. During active development, prefer the `uv --directory ... run` form, which always runs the current code.

## GitHub Copilot in VS Code

Copilot uses MCP servers in **agent mode** (Copilot Chat, VS Code 1.99+). Tools appear in the chat tools picker once the server is registered.

### Per-project (workspace)

Create `.vscode/mcp.json` in the workspace where you want Excel tools:

```json
{
  "servers": {
    "excel": {
      "command": "uv",
      "args": ["--directory", "C:/Users/Hp/OneDrive/Desktop/Excel-MCP", "run", "excel-mcp"]
    }
  }
}
```

Commit this file and teammates get the server too (they still need `uv` and their own clone path — a good reason to use the `uv tool install` route for shared setups).

### Globally (all workspaces)

Two equivalent routes:

1. **Command Palette** (`Ctrl+Shift+P`) → `MCP: Open User Configuration` — this opens your user-level `mcp.json` (on Windows: `%APPDATA%\Code\User\mcp.json`). Add the same `servers` block as above. Every workspace now has the server.

2. **One-liner** from any terminal:

   ```sh
   code --add-mcp "{\"name\":\"excel\",\"command\":\"uv\",\"args\":[\"--directory\",\"C:/Users/Hp/OneDrive/Desktop/Excel-MCP\",\"run\",\"excel-mcp\"]}"
   ```

Check it's alive: Command Palette → `MCP: List Servers` (or the MCP SERVERS section of the Extensions view) → `excel` should be running with 74 tools. In Copilot Chat, switch to agent mode and ask something like *"create a workbook at C:/temp/test.xlsx with a small table and bold headers"*.

If servers don't start at all, make sure the `chat.mcp.enabled` setting hasn't been turned off (it's on by default).

## GitHub Copilot CLI

Copilot CLI's MCP configuration is **global by default** — it lives in your user profile and applies wherever you run `copilot`.

### Interactive (recommended)

Inside a `copilot` session:

```
/mcp add
```

Fill in the prompts: name `excel`, type `local`, command `uv`, arguments `--directory, C:/Users/Hp/OneDrive/Desktop/Excel-MCP, run, excel-mcp`, tools `*`. Confirm with `/mcp show`.

### Or edit the config file directly

`%USERPROFILE%\.copilot\mcp-config.json` (create it if missing):

```json
{
  "mcpServers": {
    "excel": {
      "type": "local",
      "command": "uv",
      "args": ["--directory", "C:/Users/Hp/OneDrive/Desktop/Excel-MCP", "run", "excel-mcp"],
      "tools": ["*"]
    }
  }
}
```

`"tools": ["*"]` exposes all 74 tools; list specific names instead if you want a narrower surface (e.g. read-only: `["open_workbook", "read_range", "read_sheet", "list_sheets", "get_used_range", "find_in_workbook", "close_workbook"]`).

Restart `copilot`, then try: *"open C:/reports/sales.xlsx and tell me the used range of each sheet"*. Copilot asks permission before the first tool call unless you've allowed the server for the session.

## Claude Code

Per-project (default — stored privately for you, in this project only):

```sh
claude mcp add excel -- uv --directory C:/Users/Hp/OneDrive/Desktop/Excel-MCP run excel-mcp
```

Globally, for every project on this machine, add `--scope user`:

```sh
claude mcp add --scope user excel -- uv --directory C:/Users/Hp/OneDrive/Desktop/Excel-MCP run excel-mcp
```

(There's also `--scope project`, which writes a shareable `.mcp.json` into the current repo — the Claude Code analog of `.vscode/mcp.json`.)

Verify with `claude mcp list`, or `/mcp` inside a session.

## Troubleshooting

- **`uv` not found / spawn error** — the client may not inherit your shell PATH. Use the absolute path to uv as the command, e.g. `C:/Users/Hp/.local/bin/uv.exe`, or switch to the `uv tool install` route so the command is `excel-mcp` directly (still PATH-dependent, but `%USERPROFILE%\.local\bin` is what `uv tool update-shell` configures).
- **Server starts but no tools appear** — run the command by hand in a terminal; it should sit silently waiting on stdin (that's correct for stdio). If it prints an error instead, fix that first — usually a missing `uv sync`.
- **Spaces in the clone path** — fine in JSON configs (each arg is its own array element). In shell one-liners, quote the path.
- **COM tools error with "pywin32 is not installed"** — re-run `uv sync --extra com` (or reinstall the tool with `".[com]"`). They also require desktop Excel; on machines without it, the other 69 tools work normally.
- **Two clients, one file** — sessions live inside each server process, and each client spawns its own. Don't edit the same workbook from two clients at once; last save wins.
