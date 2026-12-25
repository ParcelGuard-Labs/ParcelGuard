"""Contract-based reconciliation. All accounting amounts in integer SGD cents."""
from collections import defaultdict
from decimal import ROUND_UP
from datetime import date, timedelta
from .files import ASOF,IDS,ACCOUNTS,dec,cents,require

def one(rows,label):
    if len(rows)!=1:raise ValueError('Missing or ambiguous '+label)
    return rows[0]

def contract(tables,s):
    """Select the pricing date in the contract and prefer an account-specific match."""
    matches=[[],[]]
    for c in tables['contracts']:
        if c['carrier_id']!=s['carrier_id'] or c['account_id'] not in (None,s['account_id']):continue
        dt=s['pickup_date'] if c['pricing_date_basis']=='PICKUP' and s['cancel_stage']!='BEFORE_PICKUP' else s['order_created_date']
        if dt and c['effective_from']<=dt<=c['effective_to']:matches[int(bool(c['account_id']))].append((c,dt))
    return one(matches[1] or matches[0],'contract for '+s['tracking_no'])

def postal(rows,code):
    ranks=[]
    for r in rows:
        k=r['match_type'];p=r['postal_pattern']
        if (k=='EXACT' and p==code) or (k=='PREFIX' and code.startswith(p)) or k=='DEFAULT':
            ranks.append(({'EXACT':999,'PREFIX':len(p),'DEFAULT':0}[k],r))
    zone=one([r for rank,r in ranks if rank==max(x[0] for x in ranks)],'postal rule for '+code)
    require(zone['serviceable'],'Unserviceable postal code '+code)
    return zone['zone_code']

def price(tables,s,ps):
    """Reprice one shipment from its packages, rounding rules, zone and applicable fees."""
    c,dt=contract(tables,s);ref=c['contract_id']
    def rules(name):return [r for r in tables[name] if r['contract_id']==ref and r.get('service_type') in (None,s['service_type'])]
    require(len(ps)==s['declared_pieces']>0,'Check package count on '+s['tracking_no'])
    cancelled=s['shipment_status']=='CANCELLED'
    require(s['shipment_status']!='RETURNED' and (not cancelled or (c['prepickup_cancel_free'] and s['cancel_stage']=='BEFORE_PICKUP' and not s['pickup_date'])),'Return or cancellation requires manual review')
    total=dec(0);dims=[];extra={};steps=[]
    for p in ps:
        dims3=[p[k] for k in ('length_cm','width_cm','height_cm')]
        require(all(v and 0<v<=c['max_dimension'] for v in dims3) and p['actual_weight']>0,'Check package dimensions or weight for '+s['tracking_no'])
        x,y,z=map(dec,dims3);actual=dec(p['actual_weight'])
        vol=x*y*z/dec(c['volumetric_divisor']) if c['volumetric_enabled'] else dec(0)
        total+=max(actual,vol)
        dims.append('×'.join(map(str,dims3)))
        steps.append(f'max({actual}, {dims[-1]}/{c["volumetric_divisor"]})' if c['volumetric_enabled'] else f'{actual} actual')
        fees=[r for r in rules('surcharge_rules') if r['charge_type']=='OVERSIZE']
        fee=one(fees,'oversize rule')
        sub=p['sub_tracking_no'] or p['package_id']
        require(sub not in extra,'Ambiguous package reference')
        extra[sub]=(cents(fee['fixed_amount']) if max(dims3)>fee['threshold'] and not cancelled else 0,
                    f'{sub}: {max(dims3)} cm vs {fee["threshold"]} cm limit. {fee["surcharge_rule_id"]}.')
    unit=dec(c['rounding_unit'])
    kg=max(dec(c['min_billable_weight']),(total/unit).to_integral_value(rounding=ROUND_UP)*unit)
    require(kg<=c['max_weight'],'Weight outside contract for '+s['tracking_no'])
    band=one([r for r in rules('base_rates') if dec(r['min_weight'])<kg<=dec(r['max_weight'])],'base rate')
    base=cents(band['base_rate']) if not cancelled else 0
    zones=rules('zone_mapping')
    start,end=[postal(zones,s[k+'_postal']) for k in ['origin','destination']]
    fees=[r for r in rules('surcharge_rules') if r['charge_type']=='AREA' and r['zone_code'] in {'PICKUP':[start],'DELIVERY':[end],'EITHER':[start,end]}[r['endpoint_policy']]]
    require(len(fees)<=1,'Ambiguous area surcharge')
    area=cents(fees[0]['fixed_amount']) if fees and not cancelled else 0
    prefix=f'{ref} · {dt} · {s["service_type"]}. '
    calc=' + '.join(steps)+f' = {total:.3f} kg, rounded up to {kg} kg. {band["rate_id"]} ({band["min_weight"]}, {band["max_weight"]}] kg.'
    if cancelled:calc='Cancelled before pickup. No base fee.'
    return dict(kg=float(kg),ref=ref,days=c['dispute_days'],service=s['service_type'],dimensions=', '.join(dims),prefix=prefix,extra=extra,BASE=(base,calc),AREA=(area,f'{start} to {end}. '+(fees[0]['surcharge_rule_id'] if fees else 'No area fee.')))

def gap(e,h,c):
    """Return new exposure in cents after prior billing. Ignore differences up to five cents."""
    if e is None:return None
    p=max(0,c-max(e-h,0))
    return p if p>5 else 0

def audit(files,tables,previous=(),carrier_ids=IDS,demo=False):
    """Rebuild from normalized source files, independent of input order."""
    shipping={};lookup=defaultdict(list);pack=defaultdict(list);bills=[];invoice_keys=set();charges={};ids=set()
    for name,t in files.items():
        for s in t.get('shipments',[]):
            key=(s['carrier_id'],s['account_id'],s['tracking_no'])
            require(key not in shipping and s['shipment_id'] not in ids,'Duplicate shipment '+str(key))
            require(key[0] in carrier_ids,'Unknown carrier')
            shipping[key]=s;ids.add(s['shipment_id'])
            if s['shared_ref']:lookup[key[:2]+(s['shared_ref'],)].append(s)
        for p in t.get('packages',[]):pack[p['shipment_id']].append(p)
        if 'invoice_headers' in t:
            h=t['invoice_headers'][0]
            key=(h['carrier_id'],h['account_id'],h['invoice_no'])
            require(key not in invoice_keys,'Invoice already imported. Replace the batch in a fresh workspace.')
            invoice_keys.add(key)
            bills.append((h,name,t['invoice_charges']))
    require(bills and shipping,'Select the invoices and internal shipping records together')
    require(set(pack)<=ids,'Orphan package rows')
    # A service month can be invoiced the following month. Its period end anchors
    # the cohort, while the actual receipt date starts the dispute window.
    months=sorted({h['period_end'][:7] for h,_,_ in bills},reverse=True)
    asof=max(date.fromisoformat(h['received_date']) for h,_,_ in bills)
    if demo:
        asof=max(asof,ASOF)
    spans=[max(int(h['period_end'][-2:]) for h,_,_ in bills if h['period_end'][:7]==m) for m in months]
    def timeline(s,h):
        # Pickups before the period are carry-in. Unlinked charges use the cut-off day.
        end=h['period_end']
        if not s:return int(end[-2:])
        pickup=s.get('pickup_date') or s.get('order_created_date') or end
        return int(min(end,max(end[:8]+'01',pickup))[-2:])
    accounts=sorted({h['account_id'] for h,_,_ in bills})
    billed=defaultdict(int);seen=set();ship={};cases=[];trace=[];warnings=[];prices={}
    old={c['sourceKey']:c for c in previous}
    counter=max([int(c['id'][4:]) for c in previous]+[0])
    for h,name,ls in sorted(bills,key=lambda x:(x[0]['invoice_date'],carrier_ids.index(x[0]['carrier_id']),x[0]['invoice_no'])):
        period=h['period_end'][:7];m=months.index(period);j=carrier_ids.index(h['carrier_id']);ac=accounts.index(h['account_id'])
        prefix=(h['carrier_id'],h['account_id'])
        require(any(k[:2]==prefix for k in shipping),'Missing shipment register for '+str(prefix))
        buckets=defaultdict(list);issue={};missing_total=0
        for l in ls:
            qid=l['charge_id']
            require(qid not in charges,'Duplicate charge ID '+qid)
            k=prefix+(l['tracking_no'],);s=shipping.get(k)
            if not s and l['shared_ref']:
                hits=lookup[prefix+(l['shared_ref'],)]
                if len(hits)==1:s=hits[0]
            require(l['charge_type'] in ('BASE','OVERSIZE','AREA') and l['charge_level']==('PACKAGE' if l['charge_type']=='OVERSIZE' else 'SHIPMENT'),'Unsupported fee or level. Check '+qid)
            tr=s['tracking_no'] if s else l['tracking_no'] or l['shared_ref'] or qid
            obj=prefix+(tr,l['charge_type'],l['sub_tracking_no'] if l['charge_type']=='OVERSIZE' else '')
            amount=cents(l['amount_excl_gst'])
            if l['billing_type']!='NORMAL':
                prev=charges.get(l['original_charge_id'])
                require(prev and prev[0]==obj and l['billing_type'] in ('ADJUSTMENT','REVERSAL'),'Unlinked adjustment '+qid)
                if l['billing_type']=='REVERSAL':require(amount==-prev[1],'Incorrect reversal '+qid)
            else:require(amount>=0,'Negative normal fee')
            charges[qid]=(obj,amount)
            buckets[obj].append((l,s,amount))
            if s:
                row=ship.setdefault((m,j,ac,tr),dict(m=m,j=j,ac=ac,day=timeline(s,h),b=0,tracking=tr,orderNo=s.get('order_no')))
                row['b']+=amount
            else:missing_total+=amount
        # Keep unmatched billed amounts in spend but out of the shipment denominator.
        if missing_total:
            ship[m,j,ac,'@'+name]=dict(m=m,j=j,ac=ac,day=timeline(None,h),b=missing_total,unmatched=True)
        for obj,items in buckets.items():
            tr,typ,sub=obj[2:];s=items[0][1];price_info=None
            if s:
                sid=s['shipment_id']
                if sid not in prices:prices[sid]=price(tables,s,pack[sid])
                price_info=prices[sid]
                if typ=='OVERSIZE':
                    extra=price_info['extra']
                    if not sub and len(extra)==1:sub=next(iter(extra))
                    require(sub in extra,'Cannot identify package on '+tr)
                    e,why=extra[sub]
                else:e,why=price_info[typ]
                why=price_info['prefix']+why+f' Expected S${e/100:.2f}.'
                days=price_info['days']
            else:
                e=None;why='No matching shipment. Verify account ownership before pricing.'
                candidates=[c for c in tables['contracts'] if c['carrier_id']==prefix[0] and c['account_id'] in (None,prefix[1]) and c['effective_from']<=h['period_end']<=c['effective_to']]
                preferred=[c for c in candidates if c['account_id']==prefix[1]] or candidates
                days=one(list({c['dispute_days'] for c in preferred}),'dispute terms')
            prior=billed[obj];current=sum(x[2] for x in items)
            billed[obj]+=current
            p=gap(e,prior,current)
            normal=[i for i,v in enumerate(items) if v[0]['billing_type']=='NORMAL']
            dup=len(normal)>1 or (obj in seen and prior>0 and bool(normal))
            if normal:seen.add(obj)
            if e is not None and billed[obj]<e-5:warnings.append([h['invoice_no'],tr,typ,'Undercharge',(e-billed[obj])/100])
            if dup and not p:warnings.append([h['invoice_no'],tr,typ,'Check repeated fee',0])
            trace.append([h['invoice_no'],tr,typ,sub or '',prior/100,current/100,None if e is None else e/100,None if p is None else p/100,why])
            if p==0:continue
            # An extra normal fee can be assigned to the last row only if the remainder is fully justified.
            index=normal[-1] if dup else max(range(len(items)),key=lambda i:items[i][2])
            l,_,b=items[index]
            if p is not None:
                require(p<=b and (len(items)==1 or (dup and p==b) or len([i for i in items if i[2]>0])==1),'Ambiguous allocation on '+tr+' — review the source lines first')
            if not s:k=4
            elif dup:k=1;why+=f' Duplicate charge. Prior S${prior/100:.2f}, current S${current/100:.2f}.'
            elif typ!='BASE':k=2
            elif l['billed_weight'] is not None and abs(l['billed_weight']-price_info['kg'])>.01:k=0;why+=f' Billed at {l["billed_weight"]} kg.'
            else:k=3
            key='|'.join([*prefix,h['invoice_no'],tr])
            if key not in issue:
                if key not in old:counter+=1
                ident=old[key]['id'] if key in old else f'CASE{counter:05}'
                deadline=date.fromisoformat(h['received_date'])+timedelta(days=days)
                issue[key]=dict(id=ident,sourceKey=key,j=j,m=m,ac=ac,account=prefix[1],period=period,day=timeline(s,h),due=(deadline-asof).days,deadline=str(deadline),received=h['received_date'],orderNo=s.get('order_no') if s else None,ordered=s['order_created_date'] if s else None,pickup=s['pickup_date'] if s else None,owner=(len(cases)+len(issue))%2,lines=[],tx=[],log=['Python audit · '+h['invoice_no']],ref='',sent='',reply='',accepted=None,reviewer=None,approved=False,closed=False,need=not s,tracking=tr if s else 'Unmatched',rawTracking=tr,invoice=h['invoice_no'],invoiceDate=h['invoice_date'],source=name)
            case=issue[key];info=price_info or {}
            case['lines'].append(dict(id=case['id']+'-'+str(len(case['lines'])+1).zfill(2),k=k,p=p,b=b,e=None if p is None else b-p,actual={'BASE':'Base freight','AREA':'Area surcharge','OVERSIZE':'Oversize'}[typ],d='Pending',reason=k,a=None,note='',type=typ,sourceLine=l['carrier_line_ref'] or l['charge_id'],chargeID=l['charge_id'],sub=sub,service=info.get('service'),zone=l['billed_zone'],bw=l['billed_weight'],kg=info.get('kg'),dims=info.get('dimensions'),contract=info.get('ref'),basis=why,expected=e,history=prior,cumulative=billed[obj],sourceRef=l['source_ref']))
        for key,case in issue.items():
            if key in old:
                c=old[key]
                require([(x['chargeID'],x['p'],x['basis']) for x in c['lines']]==[(x['chargeID'],x['p'],x['basis']) for x in case['lines']],'A prior-period change affects a case. Re-audit in an empty workspace.')
                c.update({k:case[k] for k in ('m','ac','day','period','due','deadline','received','orderNo','ordered','pickup')})
                case=c
            cases.append(case)
    require(set(old)<={c['sourceKey'] for c in cases},'Previous cases changed. Start a fresh audit.')
    return dict(cases=cases,ship=list(ship.values()),periods=months,periodDays=spans,asOf=str(asof),accounts=accounts,warnings=warnings),trace

