"""Workbook schema, canonical names and safe Excel ingestion shared with the generator."""
from datetime import date, datetime
from decimal import Decimal, ROUND_HALF_UP
from io import BytesIO
import json, re, zipfile
from pathlib import Path
from openpyxl import load_workbook

ROOT=Path(__file__).resolve().parents[1]
SCHEMA=json.loads((ROOT/'config/schema.json').read_text(encoding='utf8'))
COLS={k:[x[0] for x in v] for k,v in SCHEMA.items()}
IDS=['SWIFTPOST','PARCELJET','ORBIT_EXPRESS','NORTHLINK']
NAMES=['SwiftPost','ParcelJet','Orbit Express','Northlink']
ACCOUNTS=['SWP-001','PJT-001','ORB-001','NLK-001']
INV,SHIP,RATE=list(COLS)[:2],list(COLS)[2:4],list(COLS)[4:8]
ASOF=date(2026,12,15)

def require(ok,msg):
    if not ok: raise ValueError(msg)

def dec(x): return Decimal(str(x))
def cents(x): return int((dec(x)*100).quantize(Decimal(1),rounding=ROUND_HALF_UP))

def day(x):
    if isinstance(x,datetime): x=x.date()
    return date.fromisoformat(str(x)).isoformat()

def book(data):
    with zipfile.ZipFile(BytesIO(data)) as z:
        require(sum(x.file_size for x in z.infolist())<100_000_000,'Workbook too large')
    return load_workbook(BytesIO(data),read_only=True,data_only=True,keep_links=False)

def mappings():
    w=book((ROOT/'config/Template_Mapping.xlsx').read_bytes())
    maps={c:{s:{} for s in INV} for c in IDS}
    for c,v,s,row,raw,name in w['column_mapping'].iter_rows(min_row=2,values_only=True):
        maps[c][s][raw]=name
    w.close()
    for m in maps.values():
        for s in INV:require(list(m[s].values())==COLS[s],f'Check {s} mapping')
    return maps

def read_sheet(w,s,aliases=None,identity=None):
    sheet=w[s]
    require((sheet.max_column or 0)<=150 and (sheet.max_row or 0)<=120000,'Sheet too large')
    it=sheet.iter_rows(values_only=True)
    fields=[(aliases or {}).get(h,h) for h in next(it)]
    require(all(fields.count(h)==1 for h in COLS[s]),f'{s} has missing or repeated columns. Use the supplied template.')
    ix=[fields.index(h) for h in COLS[s]]
    # Store an optional commerce order reference without changing the shipment key.
    order_ix=None
    if s=='shipments' and 'order_no' in fields:
        require(fields.count('order_no')==1,'Duplicate order_no column')
        order_ix=fields.index('order_no')
    rows=[]
    for i,row in enumerate(it,2):
        if not any(v is not None for v in row): continue
        rec={}
        for j,(key,need,kind,_) in zip(ix,SCHEMA[s]):
            x=row[j] if j<len(row) else None
            if isinstance(x,str):x=x.strip() or None
            msg=f'{s} row {i} · check {key}'
            if identity and key=='carrier_id' and x is None:x=identity
            if x is None: require(need!='Required',msg)
            elif kind=='Date': x=day(x)
            elif kind=='Boolean':
                require(str(x).upper() in ('TRUE','FALSE','1','0'),msg)
                x=str(x).upper() in ('TRUE','1')
            elif kind in ('Number','SGD','Integer'):
                v=dec(x)
                require(v.is_finite() and abs(v)<10**10,msg)
                if kind=='Integer':require(v==int(v),msg)
                x=int(v) if v==int(v) else float(v)
            else:
                x=str(x)
                require(not re.search(r'[<>\x00-\x08]',x) and len(x)<=280,msg)
            rec[key]=x
        if order_ix is not None and order_ix<len(row) and row[order_ix] is not None:
            ref=str(row[order_ix]).strip()
            require(len(ref)<=100 and not re.search(r'[<>\x00-\x1f]',ref),'Check order_no at row '+str(i))
            rec['order_no']=ref or None
        rows.append(rec)
    return rows

def parse(data,maps,rate=False):
    w=book(data)
    try:
        if rate:
            tables={s:read_sheet(w,s) for s in RATE}
            validate_rates(tables)
            return tables
        if set(SHIP)<=set(w.sheetnames):
            return {s:read_sheet(w,s) for s in SHIP}
        require(set(INV)<=set(w.sheetnames),'Expected two invoice or shipping sheets')
        raw=list(next(w[INV[0]].values))
        # The declared ID disambiguates two carriers sharing a column layout.
        charges=list(next(w[INV[1]].values))
        record=next((r for r in w[INV[0]].iter_rows(min_row=2,values_only=True) if any(x is not None for x in r)),[])
        candidates=[]
        for cid,layout in maps.items():
            if not (set(layout[INV[0]])<=set(raw) and set(layout[INV[1]])<=set(charges)):continue
            values={layout[INV[0]].get(k):str(x or '').strip() for k,x in zip(raw,record)}
            account=values.get('account_id')
            registered=getattr(maps,'accounts',{})
            owners={k for k,v in registered.items() if v==account}
            if values.get('carrier_id') and values['carrier_id']!=cid:continue
            if owners and cid not in owners:continue
            candidates.append(cid)
        require(len(candidates)==1,'No unique carrier match. Check the carrier ID, account and mapped headings on both invoice sheets.')
        cid=candidates[0]
        t={s:read_sheet(w,s,maps[cid][s],cid) for s in INV}
        require(len(t[INV[0]])==1 and t[INV[1]],'One invoice with charges required per workbook')
        h=t[INV[0]][0]
        require(h['carrier_id']==cid and h['is_active'] and h['import_complete'],'Check carrier, version or completion status')
        require(all(l['invoice_id']==h['invoice_id'] for l in t[INV[1]]),'Incorrect invoice link')
        require(h['period_start']<=h['period_end']<=h['invoice_date']<=h['received_date'],'Invalid billing dates')
        total=sum(cents(x['amount_excl_gst']) for x in t[INV[1]])
        require(abs(total-cents(h['subtotal_excl_gst']))<=5 and abs(cents(h['subtotal_excl_gst'])+cents(h['gst_amount'])-cents(h['total_amount']))<=5,'Invoice subtotal, GST or total does not reconcile')
        return t
    finally:w.close()

def validate_rates(t):
    contracts=t['contracts']
    refs={c['contract_id'] for c in contracts}
    require(contracts,'No contracts supplied')
    for s in RATE:
        require(len({v[COLS[s][0]] for v in t[s]})==len(t[s]),'Duplicate IDs in '+s)
        require(all(r['contract_id'] in refs for r in t[s]),'Unlinked contract in '+s)
    for c in contracts:
        require(c['pricing_date_basis'] in ('PICKUP','ORDER_CREATED') and c['rounding_unit']>0 and c['dispute_days']>=0 and c['effective_from']<=c['effective_to'] and (not c['volumetric_enabled'] or (c['volumetric_divisor'] or 0)>0),'Check contract dates and parameters')
        for d in contracts:
            if c is d or c['carrier_id']!=d['carrier_id'] or c['account_id']!=d['account_id']: continue
            require(c['effective_to']<d['effective_from'] or d['effective_to']<c['effective_from'],'Overlapping contract versions')
        for svc in ('STANDARD','EXPRESS'):
            last=0
            for b in sorted([r for r in t['base_rates'] if r['contract_id']==c['contract_id'] and r['service_type']==svc],key=lambda r:r['min_weight']):
                require(b['min_weight']==last<b['max_weight'] and b['base_rate']>=0,'Invalid bands for '+svc)
                last=b['max_weight']
            require(last>=c['max_weight'],'Incomplete weight bands')
    for r in t['surcharge_rules']:
        require(r['fixed_amount']>=0 and ((r['charge_type']=='OVERSIZE' and r['charge_level']=='PACKAGE' and r['threshold'] is not None) or (r['charge_type']=='AREA' and r['charge_level']=='SHIPMENT' and r['endpoint_policy'] in ('PICKUP','DELIVERY','EITHER'))),'Invalid surcharge')


    for c in contracts:
        ref=c['contract_id']
        require(c['max_weight']>=c['min_billable_weight']>0 and c['max_dimension']>0, 'Check contract limits')
        for svc in ('STANDARD','EXPRESS'):
            fees=[r for r in t['surcharge_rules'] if r['contract_id']==ref and r['service_type'] in (None,svc)]
            zones=[z for z in t['zone_mapping'] if z['contract_id']==ref]
            require(sum(r['charge_type']=='OVERSIZE' for r in fees)==1,'Include one oversize rule per service')
            require(sum(z['match_type']=='DEFAULT' for z in zones)==1,'Include a default postal zone')
            require(len({(z['match_type'],z['postal_pattern']) for z in zones})==len(zones),'Duplicate postal rules')
            require(all(z['match_type'] in ('EXACT','PREFIX','DEFAULT') for z in zones),'Invalid postal match type')
            require(all(f['zone_code'] in {z['zone_code'] for z in zones} for f in fees if f['charge_type']=='AREA'),'Area surcharge needs a matching postal zone')
