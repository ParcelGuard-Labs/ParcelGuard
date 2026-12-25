"""Registration, template download and effective-dated contract changes."""
from copy import deepcopy
from datetime import date,timedelta
from io import BytesIO
import json,re
from openpyxl import Workbook
from openpyxl.styles import Font,PatternFill
from openpyxl.utils import get_column_letter
from .files import (IDS,NAMES,ACCOUNTS,INV,COLS,RATE,book,require,parse,mappings,validate_rates)

def defaults():
    m=mappings()
    return [dict(id=cid,account=ACCOUNTS[i],name=NAMES[i],revision=1,
                 fields=[h for s in INV for h in m[cid][s]],sheetNames=INV,header=[1,1],weight='kg',dates='YYYY-MM-DD',codeMap='BASE, AREA, OVERSIZE')
            for i,cid in enumerate(IDS)]

class CarrierLayouts(dict):
    """Runtime column mappings plus the registered default account for each carrier."""

def registry_maps(entries):
    split=len(COLS[INV[0]])
    result=CarrierLayouts({x['id']:{INV[0]:dict(zip(x['fields'][:split],COLS[INV[0]])),
                    INV[1]:dict(zip(x['fields'][split:],COLS[INV[1]]))} for x in entries})
    result.accounts={e['id']:e.get('account') for e in entries}
    return result

def add_carrier(entries,x):
    cid=x['id'].strip().upper()
    name=x['name'].strip()
    account=x['account'].strip().upper()
    require(re.fullmatch('[A-Z][A-Z0-9_]{1,24}',cid),'Use 2–25 letters, digits or underscores for the carrier ID.')
    require(re.fullmatch(r'[A-Z0-9][A-Z0-9_-]{1,24}',account),'Choose an account ID with letters, digits, - or _.')
    require(re.fullmatch(r'[A-Za-z0-9][A-Za-z0-9 .&_-]{1,31}',name) and name.lower()!='all carriers','Use a short display name, up to 32 characters.')
    require(all(c['id']!=cid and c['name'].lower()!=name.lower() and c['account']!=account for c in entries),'Carrier ID, name or account already registered.')
    cols=[v.strip() for v in x['fields']]
    require(len(cols)==sum(len(COLS[k]) for k in INV) and all(v and len(v)<=80 and v[0] not in '=+-@' and '<' not in v and '>' not in v for v in cols),'Check every source heading.')
    t=dict(defaults()[0],id=cid,name=name,account=account,fields=cols)
    require(all(len(v)==len(COLS[k]) for k,v in registry_maps([t])[cid].items()),'Duplicate heading on one sheet')
    entries.append(t)

def read_layout(data):
    wb=book(data)
    try:
        require(set(INV)<=set(wb.sheetnames),'Use invoice_headers and invoice_charges with headings on row 1.')
        result=[]
        for k in INV:
            cols=[str(v).strip() for v in next(wb[k].values) if v is not None]
            require(len(COLS[k])<=len(cols)<=150 and len(set(cols))==len(cols),'Include all columns with unique headings.')
            result.append(cols)
        return result
    finally:wb.close()

def workbook(data):
    wb=Workbook()
    wb.remove(wb.active)
    for title,rows in data.items():
        ws=wb.create_sheet(title)
        for row in rows:
            ws.append(row)
        for cell in ws[1]:
            cell.fill=PatternFill('solid',fgColor='204E47')
            cell.font=Font(color='FFFFFF',bold=True)
        ws.row_dimensions[1].height=24
        ws.freeze_panes='B2'
        ws.auto_filter.ref=ws.dimensions
        for i,values in enumerate(ws.columns,1):
            ws.column_dimensions[get_column_letter(i)].width=min(52,max(18,max(len(str(c.value)) for c in values)+4))
        for row in ws:
            for c in row:
                if c.data_type=='f':c.data_type='s'
    buf=BytesIO()
    wb.save(buf)
    return buf.getvalue()

def invoice_book(x):
    m=registry_maps([x])[x['id']]
    return workbook({k:[list(m[k])] for k in INV})

def mapping_book(entries):
    rows=[['Carrier','Version','Sheet','Position','Invoice Heading','Standard Field']]
    for cid,m in registry_maps(entries).items():
        for sheet,fields in m.items():
            rows.extend([cid,1,sheet,i,h,v] for i,(h,v) in enumerate(fields.items(),1))
    return workbook({'column_mapping':rows})

def rate_book(t):
    return workbook({k:[COLS[k]]+[[r[f] for f in COLS[k]] for r in t[k]] for k in RATE})

def template_contract(obj,cid):
    entry=next(x for x in obj['registry'] if x['id']==cid)
    t=obj['rates']
    existing=[c for c in t['contracts'] if c['carrier_id']==cid and c['account_id'] in (None,entry['account'])]
    basis=max(existing,key=lambda c:c['effective_to']) if existing else t['contracts'][0]
    start=date.fromisoformat(basis['effective_to'])+timedelta(days=1) if existing else date(2026,1,1)
    draft={k:[deepcopy(r) for r in t[k] if r['contract_id']==basis['contract_id']] for k in RATE}
    c=draft['contracts'][0]
    c.update(carrier_id=cid,account_id=basis['account_id'] if existing else entry['account'],
             effective_from=str(start),effective_to=str(date(start.year,12,31)))
    return rekey(draft,cid+'-'+start.strftime('%Y%m%d'))

def rekey(t,ref):
    require(re.fullmatch(r'[A-Za-z0-9_-]{2,60}',ref),'Use a unique contract ID with letters, digits, - or _.')
    for k in RATE:
        for i,row in enumerate(t[k],1):
            row['contract_id']=ref
            row['source_ref']=k+'!'+str(i+1)
            if k=='contracts':row['evidence_ref']='AGREEMENT-'+ref
            else:row[COLS[k][0]]=ref+'-'+k[:2].upper()+str(i)
    return t

def add_contract(current,data,entries):
    if data[:2]==b'PK':
        draft=parse(data,None,True)
    else:
        draft=json.loads(data)
        require(len(draft['contracts'])==1,'One contract per import.')
        rekey(draft,draft['contracts'][0]['contract_id'])
        draft=parse(rate_book(draft),None,True)
    require(len(draft['contracts'])==1,'One contract per import.')
    c=draft['contracts'][0]
    require(c['carrier_id'] in {e['id'] for e in entries},'Add the carrier template first.')
    require(not c['account_id'] or re.fullmatch('[A-Za-z0-9_-]{1,40}',c['account_id']),'Invalid account ID')
    require(c['contract_id'] not in {r['contract_id'] for r in current['contracts']},'Contract ID already in use.')
    updated=deepcopy(current)
    for r in updated['contracts']:
        if (r['carrier_id'],r['account_id'])!=(c['carrier_id'],c['account_id']):continue
        if r['effective_from']<=c['effective_to'] and c['effective_from']<=r['effective_to']:
            require(r['effective_from']<c['effective_from'] and r['effective_to']<=c['effective_to'],'Overlapping terms. Start after the previous version begins and cover its remaining dates.')
            r['effective_to']=str(date.fromisoformat(c['effective_from'])-timedelta(days=1))
    for k in RATE:updated[k].extend(draft[k])
    validate_rates(updated)
    return updated

