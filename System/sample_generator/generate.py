"""Standalone, deterministic fixture writer. No import of the audit engine."""
import argparse, random, sys, tempfile, shutil
from pathlib import Path
from datetime import date, timedelta
from decimal import ROUND_CEILING, ROUND_HALF_UP
from openpyxl import load_workbook
from io import BytesIO
import json,sqlite3,calendar
from openpyxl.styles import PatternFill, Font
from openpyxl.utils import get_column_letter
sys.path.insert(0,str(Path(__file__).resolve().parents[1]))
from backend.registry import defaults,registry_maps,invoice_book
from backend.files import ROOT, IDS, ACCOUNTS, INV, SHIP, COLS, mappings, parse, require, cents, dec

def export(template, dest, rows, aliases=None):
    if aliases:
        t={'fields':[a for k in INV for a in aliases[k]],'id':'TMP'}
        wb=load_workbook(BytesIO(invoice_book(t)))
    else:wb=load_workbook(ROOT/'templates'/template)
    tint=PatternFill('solid',fgColor='EFF4F2')
    for sheet,lines in rows.items():
        ws=wb[sheet]
        if sheet=='shipments' and 'order_no' not in [c.value for c in ws[1]]:
            ws.cell(1,ws.max_column+1,'order_no')
        names=[(aliases or {}).get(sheet,{}).get(c.value,c.value) for c in ws[1]]
        require(names==COLS[sheet]+(['order_no'] if sheet=='shipments' else []),'Template out of sync with mapping')
        if sheet=='shipments':
            ws.cell(1,len(names))._style=ws.cell(1,1)._style
        for j,k in enumerate(names,1):
            ws.column_dimensions[get_column_letter(j)].width=max(18,len(str(ws.cell(1,j).value))+5,min(44,max((len(str(r[j-1])) for r in lines),default=0)+3))
        for i,r in enumerate(lines,2):
            ws.append(r)
            for j,key in enumerate(names,1):
                cell=ws.cell(i,j)
                if i%2==0:cell.fill=tint
                if key in ['base_rate','amount_excl_gst','subtotal_excl_gst','gst_amount','total_amount']:cell.number_format='#,##0.00'
                if isinstance(cell.value,str):cell.data_type='s'
        ws.auto_filter.ref=ws.dimensions
        ws.freeze_panes='C2'
    wb.save(dest)

def schedule(start,end):
    a,b=[date.fromisoformat(x+'-01') for x in (start,end)]
    require(a<=b and (b.year-a.year)*12+b.month-a.month<24,'Choose a range of 1 to 24 months')
    while a<=b:
        yield a
        a=(a.replace(day=28)+timedelta(days=5)).replace(day=1)

def token(rng,n=13):
    # Opaque shipment, reference and order numbers. No date encoded in the ID.
    return ''.join(rng.choices('23456789ABCDEFGHJKLMNPQRSTUVWXYZ',k=n))

def choose_contract(terms,acct,created,pickup):
    candidates=[]
    for row in terms:
        dt=pickup if row['pricing_date_basis']=='PICKUP' else created
        if row['effective_from']<=str(dt)<=row['effective_to']:
            candidates.append(row)
    preferred=[c for c in candidates if c['account_id']==acct]
    matches=preferred or candidates
    return matches[0] if len(matches)==1 else None

def rate_input(text):
    raw=str(text).strip().rstrip('%％').strip()
    value=float(raw)
    require(0<=value<=50,'Use a percentage from 0 to 50.')
    return value

def make_month(out,period,n,seed,tables,maps,error_rate=None,entries=None):
    """Write carrier invoices and a shared shipping register. Return injected flags for tests."""
    out.mkdir()
    tag=period.strftime('%Y%m')
    ship=[]; packs=[]; answers=[]
    for j,entry in enumerate(entries or defaults()):
        cid=entry['id']
        rng=random.Random(f'{seed}/{tag}/{cid}')
        acct=entry['account']; short=acct[:3] if cid in IDS else 'X_'+cid; invoice=short+'-'+tag+'-01'
        # Group by service period. Each carrier issues the invoice after month-end.
        days=calendar.monthrange(period.year,period.month)[1]
        close=period.replace(day=days)
        issued=close+timedelta(days=1+2*j)
        received=issued+timedelta(days=j%2)
        terms=[c for c in tables['contracts'] if c['carrier_id']==cid and c['account_id'] in (None,acct)]
        active=[period.replace(day=d) for d in range(1,days+1)
                if choose_contract(terms,acct,period.replace(day=d),period.replace(day=d))]
        if not active:
            print('Skipping',cid,tag,'· no active contract for',acct)
            continue
        def associated(s):return [r for r in tables[s] if r['contract_id']==c['contract_id']]
        # Separate streams keep identities and dates stable across error-rate changes.
        ident=random.Random(f'{seed}/{tag}/{cid}/ids')
        cal=random.Random(f'{seed}/{tag}/{cid}/dates')
        pickups=[active[0],active[-1]]+cal.sample(active[1:-1],max(0,len(active)-2))
        pickups.extend(cal.choices(active,k=max(0,n-len(pickups))))
        pickups=pickups[:n]
        # Pair some consignments under one commerce order, without reusing a tracking ID.
        pairs=set(cal.sample(range(2,n-1,2),min(max(1,n//14),len(range(2,n-1,2)))))
        schedule_rows=[]
        for i,pickup in enumerate(pickups):
            if i in pairs:
                first=min(pickup,pickups[i+1])
                second=max(pickup,pickups[i+1])
                pickups[i+1]=min(second,first+timedelta(days=1)) if first+timedelta(days=1) in active else first
                pickup=first
            if i-1 in pairs:
                order_no,created,_,_=schedule_rows[-1]
            else:
                order_no='ORD-'+token(ident)
                lag=cal.randint(1,4) if i==0 else (0 if i==1 else cal.choice([0,1,1,1,2,2,3,4]))
                created=pickup-timedelta(days=lag)
            c=choose_contract(terms,acct,created,pickup)
            if not c:
                # Avoid a gap at the first supported day or a change of pricing basis.
                if i-1 in pairs:
                    order_no,created,pickup,c=schedule_rows[-1]
                else:
                    created=pickup
                    c=choose_contract(terms,acct,created,pickup)
            require(c,'Missing or conflicting contract for '+cid+' on '+str(pickup))
            schedule_rows.append((order_no,created,pickup,c))
        lines=[]
        factor={10:1.70,11:1.53,12:2.46}.get(period.month,1.12)
        target=int((dec(n)*dec(error_rate)/100).to_integral_value(rounding=ROUND_HALF_UP)) if error_rate is not None else round(n*[.058,.041,.026,.016][j%4]*factor)
        if error_rate is None:target=max(2,target)
        order=['WGT','DUP','SUR','RATE']
        choices=[order[j%4],order[(j+1)%4]]+[rng.choice([order[j%4]]*5+order) for _ in range(n)]
        positions=random.Random(f'{seed}/{tag}/{cid}/errors').sample(range(n),target)
        if error_rate is None and 0 not in positions:positions[0]=0
        injected={p:choices[k] for k,p in enumerate(positions)}
        for i,(order_no,created,pickup,c) in enumerate(schedule_rows):
            rates=associated('base_rates')
            sur=associated('surcharge_rules')
            zones=associated('zone_mapping')
            scenario=injected.get(i,'OK')
            if error_rate is None and i==0 and j==0:scenario='COMBO'
            tr=short+'-'+token(ident)
            shipment_ref='REF-'+token(ident)
            booked=rng.choice(['STANDARD','STANDARD','EXPRESS'])
            dest=rng.choice(['530001','019001','520001','098001','819001','637001','098002'])
            pcs=[(rng.randint(20,440)/100,rng.randint(12,42),rng.randint(10,24),rng.randint(6,17)) for _ in range(rng.choice([1,1,1,2,3]))]
            if scenario=='OK' and i%19==0:pcs=[(2,105,12,10)]
            if scenario=='OK' and i%23==0:pcs=[(rng.choice([1,3,5,10,20,30]),15,10,8)]
            if i==0 and j==0:
                pcs=[(2,40,30,20),(1,20,20,20)];booked='STANDARD';dest='530001'
            if scenario=='SUR':dest='018001'
            sid='SH-'+tr
            ship.append([sid,cid,acct,tr,shipment_ref,str(created),str(pickup),booked,'DELIVERED',len(pcs),None,'018001',dest,'shipments!'+str(len(ship)+2),order_no])
            wt=dec(0)
            for k,(mass,x,y,z) in enumerate(pcs,1):
                packs.append(['PK-'+tr+'-'+str(k),sid,tr+'-'+str(k),mass,x,y,z,str(created)+'T10:00:00','packages!'+str(len(packs)+2)])
                vol=dec(x*y*z)/dec(c['volumetric_divisor']) if c['volumetric_enabled'] else 0
                wt+=max(dec(mass),vol)
            step=dec(c['rounding_unit'])
            billed=max(dec(c['min_billable_weight']),(wt/step).to_integral_value(rounding=ROUND_CEILING)*step)
            band=next(r for r in rates if r['service_type']==booked and r['min_weight']<billed<=r['max_weight'])
            correct=cents(band['base_rate']);amount=correct
            if scenario in ('WGT','COMBO'):
                billed=dec(band['max_weight'])+step
                if scenario=='COMBO':billed=dec(12)
                next_band=next((r for r in rates if r['service_type']==booked and r['min_weight']<billed<=r['max_weight']),None)
                if next_band and cents(next_band['base_rate'])>correct:amount=cents(next_band['base_rate'])
                else:amount=correct+200
            if scenario=='RATE':amount+=250
            def charge(kind,value,code='',gap=0,sub=None,zone=None):
                ref=f'{invoice}-L{len(lines)+1:05}'
                lines.append([ref,invoice,ref,tr,shipment_ref,sub,kind,'PACKAGE' if sub else 'SHIPMENT',value/100,'NORMAL',None,float(billed) if kind=='BASE' else None,booked,zone,'invoice_charges!'+str(len(lines)+2)])
                if code:answers.append((ref,code,gap))
            charge('BASE',amount,('RATE' if scenario=='RATE' else 'WGT') if amount!=correct else '',amount-correct)
            if scenario=='DUP':charge('BASE',correct,'DUP',correct)
            for rule in sur:
                if rule['service_type'] not in (None,booked) or rule['charge_type']!='OVERSIZE':continue
                for k,p in enumerate(pcs,1):
                    price=cents(rule['fixed_amount'])
                    if max(p[1:])>rule['threshold']:charge('OVERSIZE',price,sub=tr+'-'+str(k))
                    elif scenario in ('SUR','COMBO') and k==1:charge('OVERSIZE',price,'SUR',price,tr+'-1')
            def zone_of(post):
                for rule in sorted(zones,key=lambda v:({'EXACT':2,'PREFIX':1,'DEFAULT':0}[v['match_type']],len(v['postal_pattern'])),reverse=True):
                    p=rule['postal_pattern'];mode=rule['match_type']
                    if mode=='DEFAULT' or (mode=='EXACT' and post==p) or (mode=='PREFIX' and post.startswith(p)):return rule['zone_code']
            for rule in sur:
                if rule['charge_type']!='AREA' or rule['service_type'] not in (None,booked):continue
                endpoints={'EITHER':['018001',dest],'PICKUP':['018001'],'DELIVERY':[dest]}[rule['endpoint_policy']]
                if rule['zone_code'] in map(zone_of,endpoints):charge('AREA',cents(rule['fixed_amount']),zone=rule['zone_code'])
        if error_rate is None and j in (0,2) and close in active:
            tr=short+'-'+token(ident);shipment_ref='REF-'+token(ident);booked='STANDARD';billed=3
            charge('BASE',700,'NOSHIP',None)
        subtotal=sum(cents(l[8]) for l in lines)
        tax=cents(dec(subtotal)/100*dec('.09'))
        head=[invoice,cid+'|'+acct+'|'+invoice,cid,acct,invoice,1,True,None,str(issued),str(received),str(period),str(close),subtotal/100,tax/100,(subtotal+tax)/100,str(issued+timedelta(days=30)),'B-'+tag,True]
        export(cid+'_Invoice.xlsx',out/(cid+'_Invoice_'+tag+'.xlsx'),{INV[0]:[head],INV[1]:lines},maps[cid])
    require(ship,'No valid contract for '+tag+'. Add a matching contract in Rate Configuration or choose a covered month.')
    export('Shipping_Records.xlsx',out/('Shipping_Records_'+tag+'.xlsx'),{SHIP[0]:ship,SHIP[1]:packs})
    return answers

def load_profile():
    dbpath=ROOT/'database/ParcelGuard.db'
    if not dbpath.exists():return defaults(),(ROOT/'config/Rate_Config.xlsx').read_bytes()
    con=sqlite3.connect(dbpath.resolve().as_uri()+'?mode=ro',uri=True)
    try:
        con.execute('BEGIN')
        entries=json.loads(con.execute('SELECT state FROM workspace WHERE id=1').fetchone()[0])['registry']
        return entries,con.execute('SELECT workbook FROM config WHERE name="rates"').fetchone()[0]
    finally:con.close()

def generate(start,end,n,seed=42,error_rate=None,folder=None,profile=None):
    """Stage a period range before publishing files. Preserve earlier runs with numbered folders."""
    require(5<=n<=2000 and (error_rate is None or 0<=error_rate<=50),'Use 5–2000 shipments per carrier and 0–50% errors.')
    entries,raw=profile or load_profile()
    maps=registry_maps(entries)
    rates=parse(raw,maps,True)
    dest=folder or ROOT.parent/'Sample Dataset'
    dest.mkdir(parents=True,exist_ok=True)
    truth=[]
    with tempfile.TemporaryDirectory(dir=dest.parent) as tmp:
        for p in schedule(start,end):
            print('Writing',p.strftime('%Y-%m'),flush=True)
            truth.extend(make_month(Path(tmp)/p.strftime('%Y-%m'),p,n,seed,rates,maps,error_rate,entries))
        for f in sorted(Path(tmp).iterdir()):
            target=dest/(f.name+' - Full Month')
            suffix=2
            while target.exists():
                target=dest/(f.name+' - Full Month ('+str(suffix)+')')
                suffix+=1
            shutil.move(str(f),str(target))
            print(len(list(target.glob('*.xlsx'))),'Excel files saved to',target)
    return truth

def main(args):
    if not args:
        print('ParcelGuard 4.1  /  Full calendar months\nSamples are written to Sample Dataset. Existing sample folders are kept. New runs use a numbered folder if needed.\n')
        entries,raw=load_profile()
        terms=parse(raw,None,True)['contracts']
        print('Contract dates by carrier (YYYY-MM-DD)')
        for t in terms:print(' ',t['carrier_id'],t['effective_from'],'to',t['effective_to'])
        start=input('First month YYYY-MM [2026-12]  ').strip() or '2026-12'
        end=input('Last month [same month]  ').strip() or start
        n=int(input('Shipments per carrier per month [300]  ').strip() or 300)
        rate=input('Error rate 0–50% (2.5 or 2.5%, blank = automatic)  ').strip()
        seed=int(input('Random seed [42]  ').strip() or 42)
        generate(start,end,n,seed,rate_input(rate) if rate else None)
    else:
        ap=argparse.ArgumentParser()
        ap.add_argument('--start',default='2026-12')
        ap.add_argument('--end')
        ap.add_argument('--seed',type=int,default=42)
        ap.add_argument('--count',type=int,default=300)
        ap.add_argument('--error-rate',type=rate_input)
        a=ap.parse_args(args)
        generate(a.start,a.end or a.start,a.count,a.seed,a.error_rate)

if __name__=='__main__':
    try:main(sys.argv[1:])
    except Exception as err:sys.exit('Stopped. '+str(err))
