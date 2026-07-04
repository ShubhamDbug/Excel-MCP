"""Structured errors surfaced to MCP clients as actionable messages."""


class ExcelMCPError(Exception):
    """Base error. The message is shown verbatim to the AI client, so it
    should state what went wrong and how to fix the call."""


class SessionNotFoundError(ExcelMCPError):
    def __init__(self, session_id: str, open_ids: list[str]):
        hint = (
            f"Open sessions: {', '.join(open_ids)}" if open_ids
            else "No workbooks are open. Call open_workbook or create_workbook first."
        )
        super().__init__(f"No workbook session '{session_id}'. {hint}")


class SheetNotFoundError(ExcelMCPError):
    def __init__(self, sheet_name: str, available: list[str]):
        super().__init__(
            f"Sheet '{sheet_name}' not found. Available sheets: {', '.join(available)}"
        )


class InvalidRangeError(ExcelMCPError):
    def __init__(self, ref: str, reason: str):
        super().__init__(
            f"Invalid range reference '{ref}': {reason}. "
            "Use A1 notation like 'A1', 'A1:C10', or 'Sheet1!A1:C10'."
        )


class InvalidPathError(ExcelMCPError):
    pass


class UnsavedChangesError(ExcelMCPError):
    def __init__(self, session_id: str, path: str):
        super().__init__(
            f"Session '{session_id}' ({path}) has unsaved changes. "
            "Call save_workbook first, or pass discard_changes=True to close anyway."
        )
