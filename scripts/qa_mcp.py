"""Run from project root via uv run --extra com python scripts/qa_mcp.py."""
import asyncio, json, sys, tempfile
from time import monotonic
from pathlib import Path
from PIL import Image
from jsonschema import Draft202012Validator
from mcp import ClientSession, StdioServerParameters
from mcp.client.stdio import stdio_client

async def run(c):
    await c.initialize()
    tools=(await c.list_tools()).tools
    schema={t.name:t.inputSchema for t in tools}
    assert len(schema)==len(tools) and schema, "Empty or duplicate registry"
    validators={}
    outputs={}
    for t in tools:
        Draft202012Validator.check_schema(t.inputSchema)
        validators[t.name]=Draft202012Validator(t.inputSchema)
        if t.outputSchema is not None:
            Draft202012Validator.check_schema(t.outputSchema)
            outputs[t.name]=Draft202012Validator(t.outputSchema)
    print(f"Validating {len(schema)} input schemas and {len(outputs)} declared output schemas")
    root=Path(tempfile.mkdtemp(prefix='excel-next-qa-'))
    Path('artifacts').mkdir(exist_ok=True)
    log=Path('artifacts') / ('qa-'+root.name+'.jsonl')
    print(log,root,len(schema),flush=True)
    ids={}
    passed=set()
    failures=[]
    def path(name): return str(root/name)
    async def call(n,**kw):
        args={k:v for k,v in ids.items() if k in schema[n]['properties']} | kw
        validators[n].validate(args)
        start=monotonic()
        result=await c.call_tool(n,args)
        elapsed=round(monotonic()-start,3)
        if not result.isError and n in outputs:
            outputs[n].validate(result.structuredContent)
        data=result.structuredContent if result.structuredContent is not None else [x.text for x in result.content]
        if not result.isError and isinstance(data,list) and len(data)==1:
            data=json.loads(data[0])
        if n=='create_workbook': assert 'session_id' in data
        with log.open('a',encoding='utf8') as f:
            print(json.dumps(dict(tool=n,args=args,error=result.isError,result=data,seconds=elapsed)),file=f)
        print(n, str(data)[:180] if result.isError else 'OK',flush=True)
        if n=='run_macro' and '--macro' not in sys.argv:
            assert result.isError and '.xlsm' in str(data)
        elif result.isError:
            failures.append(n)
        else:
            passed.add(n)
        if isinstance(data,dict):
            for k in ('session_id','connection_id'):
                if k in data: ids[k]=data[k]
        return data
    if '--macro' in sys.argv:
        await call('open_workbook',path=sys.argv[-1])
        result=await call('run_macro',macro_name='QA_Add',args=[41])
        print(result)
        assert result['result']==42
        await call('close_workbook')
        return
    if '--text' in sys.argv:
        await live(call,ids,sys.argv[-1])
        return
    await call('create_workbook',path=path('sample.xlsx'))
    if '--live' in sys.argv:
        await call('write_cell',cell='A1',value='QA')
        await call('open_in_excel')
        await call('close_workbook')
        await live(call,ids,path('sample.xlsx'))
        return
    await call('write_range',start_cell='A1',values=[['Name','Qty'],['B',2],['A',1],['A',1]])
    await call('save_workbook')
    await call('close_workbook')
    await call('open_workbook',path=path('sample.xlsx'))
    for n in 'list_open_workbooks get_workbook_info list_sheets read_sheet get_used_range'.split(): await call(n)
    await call('write_cell',cell='B2',value=5)
    for n,expected in [('history_status',5),('undo_change',2),('redo_change',5)]:
        await call(n)
        assert (await call('read_cell',cell='B2'))['value']==expected
    await call('append_rows',values=[['Z',8]])
    await call('sort_range',range='A1:B5',by_column='A',has_header=True)
    await call('remove_duplicates',range='A1:B5',has_header=True)
    await call('read_range',range='A1:B5')
    await call('find_in_workbook',query='Z')
    await call('replace_in_range',range='A2:A4',find='Z',replace='C')
    await call('set_formula',cell='C2',formula='=B2*2')
    await call('fill_formula',range='C2:C4',formula='=B2*2')
    await call('get_formula',cell='C4')
    await call('recalculate_workbook')
    assert (await call('read_calculated_range',range='C2:C4'))['values']==[[2],[10],[16]]
    await call('export_pdf',pdf_path=path('out.pdf'))
    assert (root/'out.pdf').read_bytes().startswith(b'%PDF-')
    await call('run_macro',macro_name='QA_NoOp')
    await call('add_sheet',name='Temp')
    await call('rename_sheet',name='Temp',new_name='Scratch')
    await call('copy_sheet',name='Scratch',new_name='Copy')
    await call('set_active_sheet',name='Sheet')
    await call('delete_sheet',name='Copy')
    for op in ['insert','delete']:
        await call(op+'_rows',row=2)
        await call(op+'_columns',column='B')
    await call('add_comment',cell='A1',text='QA')
    await call('get_comments')
    await call('delete_comment',cell='A1')
    await call('set_hyperlink',cell='D1',url='https://example.org')
    await call('remove_hyperlink',cell='D1')
    await call('clear_range',range='D1')
    await call('define_named_range',name='Quantities',range='B2:B4')
    await call('list_named_ranges')
    await call('delete_named_range',name='Quantities')
    for n,kw in [('set_font',dict(bold=True)),('set_fill_color',dict(color='yellow')),('set_borders',dict(style='thin')),('set_alignment',dict(horizontal='center')),('set_number_format',dict(number_format='integer')),('apply_conditional_formatting',dict(rule_type='color_scale',colors=['red','green'])),('set_cell_locked',dict(locked=False))]:
        await call(n,range='B2:B4',**kw)
    await call('get_cell_format',cell='B2')
    await call('set_column_width',columns='A',width=18)
    await call('set_row_height',rows='1',height=24)
    await call('auto_fit_columns',columns='A:B')
    for n in ['merge_cells','unmerge_cells']: await call(n,range='E1:F1')
    await call('freeze_panes',cell='A2')
    await call('apply_style_preset',range='A1:B1',preset='header')
    await call('add_data_validation',range='D2:D4',validation_type='list',options=['Yes','No'])
    await call('set_auto_filter',range='A1:B4')
    await call('set_auto_filter',remove=True)
    await call('format_as_table',range='A1:B4',table_name='Orders')
    await call('protect_sheet',sheet='Sheet')
    await call('unprotect_sheet',sheet='Sheet')
    await call('add_chart',chart_type='bar',data_range='B1:B4',categories_range='A2:A4',position='G1')
    await call('list_charts')
    await call('delete_chart',chart_index=0)
    Image.new('RGB',(32,32),'blue').save(path('qa.png'))
    await call('insert_image',image_path=path('qa.png'),cell='H2')
    await call('list_images')
    await call('delete_image',image_index=0)
    await call('export_csv',csv_path=path('sample.csv'),range='A1:B4')
    await call('import_csv',csv_path=path('sample.csv'),sheet='Scratch',start_cell='A1')
    await call('export_json',json_path=path('out.json'),range='A1:B4')
    await call('save_workbook_as',new_path=path('copy.xlsx'))
    await call('open_in_excel')
    await call('close_workbook')
    await live(call,ids,path('copy.xlsx'))
    missing=schema.keys()-passed-{'run_macro'}
    assert not missing and not failures, (missing,failures)
    print('All file and live scenarios passed. Run --macro separately for VBA execution.')

async def live(call,ids,target):
    await call('live_connect',path=target)
    if 'connection_id' in ids:
        await call('live_status')
        addr=dict(sheet='Sheet',range='J2:K2' if '--text' in sys.argv else 'J1:K1')
        await call('live_read_range',**addr)
        await call('live_write_range',**addr,values=[['QA','Test']] if '--text' in sys.argv else [[12,'=J1*2']])
        written=[['QA','Test']] if '--text' in sys.argv else [[12,24]]
        for n,expected in [('live_undo',written),('live_redo',[[None,None]]),('live_disconnect',written)]:
            assert (await call('live_read_range',**addr))['values']==expected
            await call(n)

async def main():
    env={'EXCEL_MCP_ALLOW_MACROS':'1'} if '--macro' in sys.argv else {}
    params=StdioServerParameters(command=sys.executable,args=['-m','excel_mcp.server'],env=env)
    async with stdio_client(params) as streams, ClientSession(*streams) as c:
        await run(c)
if __name__=='__main__': asyncio.run(main())
