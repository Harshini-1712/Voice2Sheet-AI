"""Contextual spreadsheet search and conservative natural-language shortcuts."""
import re
from decimal import Decimal, InvalidOperation
from difflib import SequenceMatcher
from openpyxl.utils import get_column_letter

def norm(s):
    return ' '.join(re.findall(r'\w+', str(s).casefold()))

def answer(excel, command):
    s=command.strip().rstrip('?! .'); low=s.casefold()
    ws=excel.active_sheet
    headers=[str(c.value or get_column_letter(c.column)) for c in ws[1]]
    ctx=getattr(excel,'search_context',None)
    request=re.sub(r"^(?:(?:please|can you|could you|would you|i want you to)\s+)+", "", s, flags=re.I)
    m=re.fullmatch(r'(?:find|search(?: for)?|look up|locate|look for|retrieve|fetch|check for|show me (?:the )?(?:record|entry|details)(?: for| of)?|get (?:the )?details (?:for|of))(?:\s+(?:the )?(?:number|id|record|entry|name))?\s+(.+)',request,re.I)
    if m and not re.match(r'(?:and replace|(?:the )?(?:max|minimum|highest|lowest|average|total|sum|maximum))\b',m[1],re.I):
        target=re.sub(r'\s+(?:in|from) (?:the |this |current )?(?:excel |spread)?sheet$', '', m[1], flags=re.I).strip('"\' ')
        key=norm(target)
        def number(v):
            try:
                n=Decimal(str(v).strip().replace(',', ''))
                return n if n.is_finite() else None
            except (InvalidOperation, ValueError): return None
        spoken={'zero':0,'one':1,'two':2,'three':3,'four':4,'five':5,'six':6,'seven':7,'eight':8,'nine':9,'ten':10}
        numeric=number(target)
        if numeric is None and key in spoken and re.search(r'\b(?:number|id|record)\b',request,re.I): numeric=Decimal(spoken[key])
        def matches(v):
            if v is None or not key: return False
            if numeric is not None: return number(v)==numeric
            return norm(v)==key or (' '+key+' ') in (' '+norm(v)+' ')
        id_names={'id','number','no','s no','sno','sl no','slno','serial number','identifier','serial no','record id','employee id','customer id','roll number','roll no'}
        explicit_id = numeric is not None and re.search(r'\b(?:number|id|record)\b', request, re.I)
        rows = []
        fallback = None
        for candidate in [ws] + [sheet for sheet in excel.workbook.worksheets if sheet != ws]:
            candidate_rows = iter(candidate.iter_rows(values_only=True))
            first = next(candidate_rows, ())
            has_headers = not any(isinstance(value, (int, float)) for value in first)
            hits = [(r, row) for r, row in enumerate(candidate_rows, 2) if any(matches(value) for value in row)]
            if any(matches(value) for value in first) and (not has_headers or not hits):
                hits.insert(0, (1, first))
            if not hits:
                continue
            fields = ([str(cell.value if cell.value is not None else cell.column_letter)
                       for cell in candidate[1]] if has_headers else
                      [get_column_letter(i) for i in range(1, candidate.max_column + 1)])
            if not explicit_id:
                ws, rows, headers = candidate, hits, fields
                break
            ids = [i for i, field in enumerate(fields) if norm(field) in id_names]
            preferred = [(r, row) for r, row in hits if any(matches(row[i]) for i in ids)]
            if preferred:
                ws, rows, headers = candidate, preferred, fields
                break
            if fallback is None:
                fallback = (candidate, hits, fields)
        if not rows and fallback is not None:
            ws, rows, headers = fallback
        row_numbers=[r for r,row in rows]
        excel.search_context=(ws.title,row_numbers,target,headers) if row_numbers else None
        return {'success':bool(row_numbers),'message':f'Match found: {len(row_numbers)} record(s) in {ws.title}. What specific details do you need? Available fields: '+', '.join(headers) if row_numbers else f'No match found for {target} in the workbook. Check the value or spelling.','query_only':True}
    if ctx and ctx[0] in excel.workbook.sheetnames:
        ws=excel.workbook[ctx[0]]
        headers=ctx[3] if len(ctx)>3 else [str(c.value or get_column_letter(c.column)) for c in ws[1]]
        if low in ('cancel','forget search','clear search','never mind'):
            excel.search_context=None; return {'success':True,'message':'Search cleared.','query_only':True}
        q=norm(re.sub(r'\b(?:please|only|show|me|give|tell|what|is|the|for|of|its|their|i|want|need|just|details|about|month|oda|mattum|matum|sollu|sollunga)\b',' ',low.replace("'s","").replace("’s","")))
        aliases={'jan':'january','feb':'february','mar':'march','apr':'april','jun':'june','jul':'july','aug':'august','sep':'september','sept':'september','oct':'october','nov':'november','dec':'december'}
        def tokens(v): return {aliases.get(t,t) for t in norm(v).split()}
        qt=tokens(q); cols=[]
        if qt & set(aliases.values()):
            qt -= {"sales", "amount", "revenue", "value"} if not any(qt <= tokens(h) for h in headers) else set()
        if q in ('all','everything','all information'): cols=list(range(1,len(headers)+1))
        else:
            for i,h in enumerate(headers,1):
                ht=tokens(h)
                if ht and (ht<=qt or qt<=ht) and qt: cols.append(i)
            if len(cols)>1:
                exact=[i for i in cols if tokens(headers[i-1])==qt]
                if exact: cols=exact
        if cols:
            data=[[headers[i-1] for i in cols]]
            for r in ctx[1]:
                vals=[]
                for i in cols:
                    v=ws.cell(r,i).value
                    if isinstance(v,str) and v.startswith('='):
                        try: v=excel._calculate_formula(v)
                        except Exception: pass
                    vals.append(v)
                data.append(vals)
            msg='; '.join(', '.join(f'{h}: {v if v is not None else "empty"}' for h,v in zip(data[0],row)) for row in data[1:])
            return {'success':True,'message':msg,'query_only':True,'query_data':data}
        if not re.search(r'\b(?:write|put|enter|set|change|update|replace|delete|remove|clear|create|add|insert|sort|format|calculate|read|switch|save|download|sum|average|make|rename|copy|help|undo|redo|open|count|plot|describe)\b',low):
            return {'success':False,'message':'Which field do you need? Available fields: '+', '.join(headers),'query_only':True}
        excel.search_context=None
    return None

def shortcut(command):
    s=re.sub(r'^(?:please\s+|(?:can|could|would) you\s+|i (?:want|need) you to\s+)+','',command.strip(),flags=re.I).rstrip('?!')
    cell=r'([A-Za-z]{1,3}[1-9]\d*)'
    for pattern,reverse in [(rf'(?:change|update|modify|set|make|correct|edit)\s+(?:cell\s+)?{cell}\s+(?:to|as|with|equal to)\s+(.+)',False),(rf'(?:put|write|enter|type|place|store|record|fill|insert|add)\s+(.+?)\s+(?:in|into|at|to)\s+(?:cell\s+)?{cell}',True)]:
        m=re.fullmatch(pattern,s,re.I)
        if m:
            a,b=m.groups(); c,v=(b,a) if reverse else (a,b)
            return {'action':'write_cell','params':{'cell':c.upper(),'value':v.strip('"\'')}}
    m=re.fullmatch(rf'(?:tell me|show me|read out|what is|what\'s|how much is|give me)\s+(?:(?:the )?(?:value|content|contents|information)\s+)?(?:in |of |at )?(?:cell )?{cell}',s,re.I)
    if m:return {'action':'read_cell','params':{'cell':m[1].upper()}}
    return None
