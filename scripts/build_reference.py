"""Generate portable examples from successful MCP QA calls, then render the reference."""
import json, sys, asyncio, re
from pathlib import Path
from mcp import ClientSession, StdioServerParameters
from mcp.client.stdio import stdio_client
from jsonschema import Draft202012Validator

dest=Path('src/excel_mcp/examples.json')
def portable(v):
    if isinstance(v,str) and re.match(r'^[A-Za-z]:[\\/]',v):
        return 'C:/QA/'+Path(v).name
    return v

def extract(paths):
    examples={}
    for path in paths:
        for line in Path(path).read_text(encoding='utf8').splitlines():
            entry=json.loads(line)
            if entry['error']: continue
            n=entry['tool']
            args={k:'<'+k+'>' if k in ('session_id','connection_id') else portable(v) for k,v in entry['args'].items()}
            result=entry['result']
            examples.setdefault(n,dict(arguments=args,returns=sorted(result) if isinstance(result,dict) else []))
    assert len(examples)==84
    dest.write_text(json.dumps(examples,indent=2,sort_keys=True)+'\n',encoding='utf8')

async def build():
    examples=json.loads(dest.read_text())
    server=StdioServerParameters(command=sys.executable,args=['-m','excel_mcp.server'])
    async with stdio_client(server) as streams, ClientSession(*streams) as c:
        await c.initialize()
        tools=(await c.list_tools()).tools
        assert len(tools)==len(examples)==84 and {t.name for t in tools}==examples.keys()
        for n,args in [('list_open_workbooks',{'typo':1}),('write_cell',{}),('history_status',{'session_id':'unknown'})]:
            result=await c.call_tool(n,args)
            assert result.isError, (n,result)
    lines=['# Excel Next tool reference','', 'Use the short names below with MCP tools/call. In Codex the prefix is mcp__excel_next__. Replace the example folder C:/QA with an existing folder. Replace <session_id> and <connection_id> with the returned IDs. Examples are independent and assume the named sheets, objects and inputs exist. Output keys show one successful response and can vary with options. Clients may return JSON in text content. Check isError before parsing.', '',
    '## File workflow','', 'Call create_workbook with an unused path or open_workbook with an existing file. Use the returned session_id for edits. Call save_workbook and then close_workbook. Omitted sheet names normally select the active sheet. Use list_sheets to check names. Use read_range with next_range to continue truncated reads. Recalculate before reading cached formula results.','','## Live workflow','', 'Open the file in Windows desktop Excel. If using open_in_excel, close the file session afterward. Call live_connect with the same absolute path. Pass connection_id, sheet and an unqualified range to live_read_range or live_write_range. Use live_undo and live_redo before disconnecting. Save in Excel. live_disconnect clears history and leaves Excel open.','','## Recovery','', 'For an invalid session use list_open_workbooks. After a restart reopen the saved file. For conflicting changes inspect both versions before proceeding. For range errors check sheet names, dimensions and the starting cell. File and live histories each retain up to 20 changes. Undo cannot reverse external macro effects or remove exported files. Undo of Save As keeps both files. Avoid simultaneous live and file editing of one path.','','## Index','']
    tools.sort(key=lambda t:t.name)
    lines.extend(f'- [{t.name}](#{t.name})' for t in tools)
    total=0
    for t in tools:
        s=t.inputSchema
        Draft202012Validator.check_schema(s)
        ex=examples[t.name]
        Draft202012Validator(s).validate(ex['arguments'])
        assert t.description and s['examples']==[ex['arguments']]
        lines+=['','## '+t.name,'',t.description.split('Example arguments:')[0].strip(),'','```json',json.dumps({'name':t.name,'arguments':ex['arguments']},ensure_ascii=False),'```','']
        if ex['returns']: lines+=['Example response fields include '+', '.join('`'+k+'`' for k in ex['returns'])+'.','']
        if s['properties']: lines+=['| Argument | Type | Required or default | Meaning |','|---|---|---|---|']
        def typ(p):
            if 'anyOf' in p:return ' or '.join(map(typ,p['anyOf']))
            if p.get('type')=='array':return 'array of ('+typ(p['items'])+')'
            return str(p.get('type','JSON value'))
        for k,p in s['properties'].items():
            total+=1
            assert p['description']
            default='required' if k in s.get('required',[]) else '`'+json.dumps(p.get('default'))+'`'
            lines.append(f"| `{k}` | {typ(p)} | {default} | {p['description']} "+', '.join(p.get('enum',[]))+' |')
    Path('docs/TOOLS.md').write_text('\n'.join(lines)+'\n',encoding='utf8')
    print(len(tools),'tools',total,'fields verified')
if __name__=='__main__':
    if sys.argv[1:]:extract(sys.argv[1:])
    asyncio.run(build())
