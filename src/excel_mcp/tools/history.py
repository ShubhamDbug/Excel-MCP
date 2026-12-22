"""Undo and redo for file-based workbook sessions."""

from ..app import mcp
from ..history import history
from ..session import manager


@mcp.tool()
def undo_change(session_id: str) -> dict:
    """Undo one file session change. Undoing a save may restore previous disk contents.
    Save As undo switches back to the source and keeps both files. First save keeps the file.
    External changes can block undo. Use live_undo for live writes.
    """
    return history.step(session_id, backwards=True)


@mcp.tool()
def redo_change(session_id: str) -> dict:
    """Reapply the latest undone edit in this workbook session."""
    return history.step(session_id, backwards=False)


@mcp.tool()
def history_status(session_id: str) -> dict:
    """Show how many edits can be undone or redone (up to 20 each)."""
    manager.get(session_id)
    return {"undo_available": len(history.undo[session_id]),
            "redo_available": len(history.redo[session_id])}
