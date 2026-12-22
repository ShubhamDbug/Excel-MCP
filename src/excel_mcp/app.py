"""Shared FastMCP application instance. Tool modules import `mcp` from here."""

from functools import wraps
from inspect import signature

from mcp.server.fastmcp import FastMCP
from .profiles import READS as READ_ONLY, enabled, profile
import asyncio


class ReversibleFastMCP(FastMCP):
    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        self._gate = asyncio.Lock()
        self._fields = {}

    async def list_tools(self):
        from .catalog import describe
        return [describe(t, READ_ONLY) for t in await super().list_tools() if enabled(t.name)]

    async def call_tool(self, name, arguments):
        from mcp.server.fastmcp.exceptions import ToolError
        if name not in self._fields or not enabled(name):
            raise ToolError(f"TOOL_UNAVAILABLE: {name} is unavailable in {profile()}. Call tools/list.")
        fields = self._fields[name]
        unknown = set(arguments or {}) - fields
        if unknown:
            raise ToolError(f"UNKNOWN_ARGUMENT: {name} received {sorted(unknown)}. Accepted: {sorted(fields)}")
        async with self._gate:
            return await super().call_tool(name, arguments)

    def tool(self, *args, **kwargs):
        register = super().tool(*args, **kwargs)

        def decorator(fn):
            self._fields[fn.__name__] = set(signature(fn).parameters)
            if fn.__name__ in READ_ONLY or fn.__name__ in {
                "open_workbook", "create_workbook", "close_workbook",
                "undo_change", "redo_change", "history_status",
                "live_connect", "live_disconnect", "live_read_range",
                "live_write_range", "live_undo", "live_redo", "live_status",
            }:
                return register(fn)

            @wraps(fn)
            def reversible(*pos, **named):
                from .history import history

                bound = signature(fn).bind(*pos, **named)
                session_id = bound.arguments.get("session_id")
                if not session_id:
                    return fn(*pos, **named)
                snapshot = history.capture(session_id)
                try:
                    result = fn(*pos, **named)
                except Exception:
                    history.restore_snapshot(session_id, snapshot)
                    raise
                history.record(session_id, fn.__name__, snapshot)
                return result

            return register(reversible)

        return decorator

mcp = ReversibleFastMCP(
    "excel-next",
    instructions=(
        f"Profile {profile()}. Replace example IDs and paths. "
        + ("Use open_workbook, inspect with session_id, then close_workbook. " if profile()=="readonly"
           else "File tools use session_id from open_workbook or create_workbook. Save before closing. "
           if profile()!="live" else "")
        + ("Live tools use connection_id from live_connect. Save in Excel, then live_disconnect. "
           if profile() in {"full","live"} else "")
        + "Use one mode per file. Undo cannot reverse external macro effects or exports."
    ),
)
