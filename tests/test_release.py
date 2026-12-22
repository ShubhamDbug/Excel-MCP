"""Regression checks for disk boundaries and the public MCP interface."""
import asyncio
import sys
from pathlib import Path
import pytest
from mcp import ClientSession, StdioServerParameters
from mcp.client.stdio import stdio_client
from excel_mcp.storage import commit, version
from excel_mcp.errors import ExcelMCPError
from excel_mcp.profiles import PROFILES


def test_interrupted_and_stale_commit(tmp_path):
    path = tmp_path / "data.bin"
    path.write_bytes(b"original")
    original = version(path)
    def interrupted(p):
        p.write_bytes(b"partial")
        raise OSError("interruption")
    with pytest.raises(OSError):
        commit(path, original, interrupted)
    assert path.read_bytes() == b"original" and list(tmp_path.iterdir()) == [path]
    path.write_bytes(b"other")
    with pytest.raises(ExcelMCPError, match="FILE_CONFLICT"):
        commit(path, original, lambda p: p.write_bytes(b"stale"))
    assert path.read_bytes() == b"other"


@pytest.mark.parametrize("profile", PROFILES)
def test_public_profile(profile, tmp_path):
    async def test():
        env = {"EXCEL_MCP_PROFILE":profile, "EXCEL_MCP_ROOTS":str(tmp_path)}
        server = StdioServerParameters(command=sys.executable, args=["-m","excel_mcp.server"], env=env)
        async with stdio_client(server) as streams, ClientSession(*streams) as c:
            await c.initialize()
            tools = (await c.list_tools()).tools
            names = {t.name for t in tools}
            if profile == "full":
                assert len(names)==84
            else:
                assert names==PROFILES[profile]
                denied=await c.call_tool("run_macro",{"session_id":"test","macro_name":"Example"})
                assert denied.isError and "TOOL_UNAVAILABLE" in denied.content[0].text
            if "create_workbook" in names:
                result=await c.call_tool("create_workbook",{"path":str(tmp_path.parent/"outside.xlsx")})
                assert result.isError and "PATH_DENIED" in result.content[0].text
            if profile=="readonly":
                denied=await c.call_tool("save_workbook",{"session_id":"test"})
                assert denied.isError and "TOOL_UNAVAILABLE" in denied.content[0].text
    asyncio.run(test())
