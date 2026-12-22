"""Workbook lifecycle tools: open, create, save, close, inspect."""

from ..app import mcp
from ..errors import InvalidPathError
from ..session import manager, validate_file_path


def _session_info(session) -> dict:
    wb = session.workbook
    return {
        "session_id": session.session_id,
        "path": str(session.path),
        "sheets": wb.sheetnames,
        "active_sheet": wb.active.title,
        "unsaved_changes": session.dirty,
    }


@mcp.tool()
def open_workbook(path: str) -> dict:
    """Open an existing Excel file (.xlsx or .xlsm) for reading and editing.

    Returns session_id for file tools. Use an absolute path. Save changes with
    save_workbook. For a workbook open in Excel use live_connect instead.
    """
    return _session_info(manager.open(path))


@mcp.tool()
def create_workbook(path: str, overwrite: bool = False) -> dict:
    """Create a new .xlsx workbook at the given absolute path. For VBA, open an existing .xlsm.

    The file is not written to disk until save_workbook. Fails if the file
    already exists unless overwrite=True. Returns a session_id for editing.
    """
    return _session_info(manager.create(path, overwrite=overwrite))


@mcp.tool()
def save_workbook(session_id: str) -> dict:
    """Write the workbook's in-memory changes to its file on disk."""
    session = manager.save(session_id)
    return {"saved": True, "path": str(session.path)}


@mcp.tool()
def save_workbook_as(session_id: str, new_path: str) -> dict:
    """Save a copy at an unused absolute path and switch the session to it. Keep the same extension. This does not create VBA modules."""
    target = validate_file_path(new_path, {".xlsx", ".xlsm"}, must_exist=False)
    if target.exists():
        raise InvalidPathError(f"File already exists: {target}. Choose a new path.")
    session = manager.save(session_id, new_path)
    return {"saved": True, "path": str(session.path)}


@mcp.tool()
def close_workbook(session_id: str, discard_changes: bool = False) -> dict:
    """Close a workbook session and free its memory.

    Refuses to close if there are unsaved changes, unless discard_changes=True.
    """
    session = manager.close(session_id, discard_changes=discard_changes)
    return {"closed": True, "path": str(session.path)}


@mcp.tool()
def list_open_workbooks() -> list[dict]:
    """List file sessions and their session_id values on this server. Excludes desktop Excel windows and live connections."""
    return [_session_info(s) for s in manager.list()]


@mcp.tool()
def get_workbook_info(session_id: str) -> dict:
    """Get workbook details: sheet names plus each sheet's used-range dimensions."""
    session = manager.get(session_id)
    info = _session_info(session)
    info["sheet_details"] = [
        {
            "name": ws.title,
            "used_range": ws.dimensions,
            "rows": ws.max_row,
            "columns": ws.max_column,
        }
        for ws in session.workbook.worksheets
    ]
    return info
