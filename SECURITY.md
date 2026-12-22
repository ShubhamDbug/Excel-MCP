# Deployment boundaries

Run one local stdio server per trusted user. There is no network authentication or tenant isolation. EXCEL_MCP_ROOTS accepts absolute directories separated by semicolons on Windows or colons on Unix. If omitted, host filesystem permissions apply. The root check covers requested file paths, not links or code inside a workbook. Use trusted documents and restrict the host account. Profiles restrict both discovery and execution.

The full profile advertises run_macro. It refuses execution unless EXCEL_MCP_ALLOW_MACROS=1. Enable it only on a dedicated trusted instance. VBA runs with desktop Excel privileges. Formula evaluation and live editing can trigger Excel behavior beyond the changed cells. Undo covers neither external effects nor exported files.

File saves use optimistic conflict checks. A separate process can still modify a file between the last check and replacement. Native Excel saves, macro effects and exports have separate behavior. Keep backups. The server stores workbook snapshots in memory. QA logs can contain file paths, values and arguments. Keep artifacts private.
