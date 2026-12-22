import asyncio, tempfile, sys, json
from pathlib import Path
from mcp import ClientSession, StdioServerParameters
from mcp.client.stdio import stdio_client

async def test():
    p=Path(tempfile.mkdtemp(prefix="qa-revert-"))
    a,b=str(p/'source.xlsx'),str(p/'copy.xlsx')
    async with stdio_client(StdioServerParameters(command=sys.executable,args=['-m','excel_mcp.server'])) as streams, ClientSession(*streams) as c:
        await c.initialize()
        async def call(n,**kw):
            r=await c.call_tool(n,kw)
            print(n,r.content[0].text)
            if r.isError: return {}
            return json.loads(r.content[0].text)
        s=(await call('create_workbook',path=a))['session_id']
        await call('write_cell',session_id=s,cell='A1',value='initial')
        await call('save_workbook',session_id=s)
        await call('save_workbook_as',session_id=s,new_path=b)
        other=(await call('open_workbook',path=a))['session_id']
        await call('write_cell',session_id=other,cell='A1',value='other edit')
        await call('save_workbook',session_id=other)
        await call('close_workbook',session_id=other)
        await call('undo_change',session_id=s)
        fresh=(await call('open_workbook',path=a))['session_id']
        result=await call('read_cell',session_id=fresh,cell='A1')
        print('Source preserved:',result.get('value')=='other edit','Copy present:',Path(b).exists())
        assert result.get('value')=='other edit' and Path(b).exists()
asyncio.run(test())
