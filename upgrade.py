from io import BytesIO
import re
from openpyxl import load_workbook
from openpyxl.utils.cell import range_boundaries
from conversation import norm

def snapshot(e):
    b=BytesIO(); e.workbook.active=e.workbook.index(e.active_sheet); e.workbook.save(b); return b.getvalue()

def restore_snapshot(e,b):
    e.workbook=load_workbook(BytesIO(b)); e.active_sheet=e.workbook.active; e.search_context=None; e._reader=None

def stack(e,name):
    if not hasattr(e,name): setattr(e,name,[])
    return getattr(e,name)

def remember(e,b):
    s=stack(e,'undo_stack'); s.append(b); del s[:-20]; stack(e,'redo_stack').clear()

def undo_redo(e,redo=False):
    src=stack(e,'redo_stack' if redo else 'undo_stack'); dst=stack(e,'undo_stack' if redo else 'redo_stack')
    if not src: return {'success':False,'message':'Nothing to '+('redo' if redo else 'undo')+'.'}
    dst.append(snapshot(e)); restore_snapshot(e,src.pop()); return {'success':True,'message':'Redone.' if redo else 'Undone.'}

def extra(e,command):
    s=command.strip().rstrip('?.!'); low=s.casefold(); ws=e.active_sheet
    m=re.fullmatch(r'(?:please )?(?:open|visit|switch to|go to|take me to|show me) (?:the )?(?:worksheet |sheet )?(.+)',s,re.I)
    if m:
        names=[n for n in e.workbook.sheetnames if norm(n)==norm(m[1])]
        if names:return {'action':'switch_sheet','params':{'name':names[0]}}
    m=re.fullmatch(r'(?:rename|change the name of|call) (?:the )?(?:current sheet|this sheet|this worksheet)(?: to| as)? (.+)',s,re.I)
    if m:return {'action':'rename_sheet','params':{'old_name':ws.title,'new_name':m[1]}}
    m=re.fullmatch(r'rename (?:the )?(?:sheet |worksheet )?(.+?) to (.+)', s, re.I)
    if m:
        names = [name for name in e.workbook.sheetnames if name.casefold() == m[1].strip().casefold()]
        if names:
            return {'action': 'rename_sheet', 'params': {'old_name': names[0], 'new_name': m[2].strip()}}
    m=re.fullmatch(r'(?:please )?(?:create|make|draw|plot|generate) (?:a )?(bar|pie|line) (?:chart|graph)(?: (?:from|using|for) (?:range )?([A-Za-z]+[0-9]+)\s*(?::|to)\s*([A-Za-z]+[0-9]+))?',s,re.I)
    if m:
        if ws.max_column < 2:return None
        return {'action':'chart_'+m[1].lower(),'params':{'data_range':f'{m[2] or "A1"}:{m[3] or "B"+str(ws.max_row)}'}}
    return None

def query(e,command):
    s=command.strip().rstrip('?.!'); ws=e.active_sheet
    if re.fullmatch(r'(?:describe|summarize|summarise|give me a summary of) (?:the |this |current )?(?:sheet|data|spreadsheet)',s,re.I):
        return {'success':True,'message':f'{ws.title}: {ws.max_row} rows, {ws.max_column} columns. Fields: '+', '.join(str(c.value or c.column_letter) for c in ws[1]),'query_only':True}
    if re.fullmatch(r'(?:describe|read|summarize|summarise) (?:the |last )?chart',s,re.I):
        return {'success':True,'message':getattr(e,'chart_summary','No chart has been created in this session.'),'query_only':True}
    m=re.fullmatch(r'(?:count|how many|number of) (.+?) (?:in|with|where|belong to|are) (.+)',s,re.I)
    if m:
        target=m[2]; headers=[str(c.value or '') for c in ws[1]]; explicit=re.fullmatch(r'(.+?)\s*(?:=| is )\s*(.+)',target)
        if explicit:
            cols=[i for i,h in enumerate(headers) if norm(h)==norm(explicit[1])]; target=explicit[2]
        else: cols=list(range(len(headers)))
        if not cols:return {'success':False,'message':'Which category column? '+', '.join(headers),'query_only':True}
        hits={i:0 for i in cols}
        for row in ws.iter_rows(min_row=2,values_only=True):
            for i in cols:
                if norm(row[i])==norm(target):hits[i]+=1
        found=[i for i,n in hits.items() if n]
        if len(found)>1:return {'success':False,'message':'Specify a column: '+', '.join(headers[i] for i in found),'query_only':True}
        n=hits[found[0]] if found else 0
        return {'success':True,'message':f'{n} matching records for {target}.','query_only':True}
    return None

def chart_data(e,params):
    ws=e.active_sheet; bounds=range_boundaries(params.get('data_range') or f"{params.get('start','A1')}:{params.get('end','B10')}"); a,b,c,d=bounds
    rows=[[ws.cell(r,i).value for i in range(a,c+1)] for r in range(b,min(d,ws.max_row)+1)]
    for row in rows[1:]:
        for i,v in enumerate(row):
            if isinstance(v,str) and v.startswith('='):row[i]=e._calculate_formula(v)
    nums=[v for row in rows[1:] for v in row[1:2] if isinstance(v,(int,float)) and not isinstance(v,bool)]
    e.chart_summary=f'Chart has {len(nums)} numeric values. '+(f'Total {sum(nums):g}, minimum {min(nums):g}, maximum {max(nums):g}.' if nums else 'No numeric values.')
    return rows
