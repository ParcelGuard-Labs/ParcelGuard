"""SQLite stores source workbooks, rates, reconciliation rows and case progress.
Every mutation has an optimistic revision check and an atomic transaction."""
import json, sqlite3, io, zipfile, csv, re
from datetime import datetime
from .files import ROOT, IDS, NAMES, INV, RATE, parse, mappings, require
from .audit import audit
from .registry import *

def encode(obj):return json.dumps(obj,separators=(',',':'),ensure_ascii=False,allow_nan=False)
def pack(entries):
    b=io.BytesIO()
    with zipfile.ZipFile(b,'w',zipfile.ZIP_DEFLATED) as z:
        for name,body in entries.items():z.writestr(name,body)
    return b.getvalue()

def unpack(raw):
    with zipfile.ZipFile(io.BytesIO(raw)) as z:
        require(sum(v.file_size for v in z.infolist())<150_000_000 and len(z.namelist())<=250,'Archive exceeds limits')
        require(len(set(z.namelist()))==len(z.namelist()),'Repeated filename')
        return {n:z.read(n) for n in z.namelist() if not n.endswith('/')}

def empty(user=0,registry=None):
    return dict(registry=registry or defaults(),user=user,cases=[],ship=[],periods=[],accounts=[],warnings=[],history=[],imports=[],notice=0,templates=[],label='Local')

def initialize(path):
    path.parent.mkdir(parents=True,exist_ok=True)
    db=sqlite3.connect(path)
    db.executescript("""
    CREATE TABLE IF NOT EXISTS workspace(id INTEGER PRIMARY KEY, revision INTEGER NOT NULL, state TEXT NOT NULL);
    CREATE TABLE IF NOT EXISTS config(name TEXT PRIMARY KEY, workbook BLOB NOT NULL);
    CREATE TABLE IF NOT EXISTS source(name TEXT PRIMARY KEY, workbook BLOB NOT NULL);
    CREATE TABLE IF NOT EXISTS audit_items(id INTEGER PRIMARY KEY, item TEXT NOT NULL);
    """)
    with db:
        if not db.execute('select 1 from workspace').fetchone():
            cfg=(ROOT/'config/Rate_Config.xlsx').read_bytes()
            parse(cfg,mappings(),True)
            db.execute('insert into config values (?,?)',('rates',cfg))
            db.execute('insert into workspace values (1,0,?)',(encode(empty()),))
    db.close()

def read(db):
    rev,body=db.execute('select revision,state from workspace').fetchone()
    return rev,json.loads(body)

def rates(db):return db.execute('select workbook from config where name="rates"').fetchone()[0]
def view(db):
    rev,obj=read(db)
    obj['revision']=rev;obj['templates']=obj['registry']
    obj['rates']=parse(rates(db),None,True)
    return obj

def save(db,rev,obj):
    require(db.execute('update workspace set revision=revision+1,state=? where id=1 and revision=?',(encode(obj),rev)).rowcount==1,'Workspace changed in another tab. Reload first.')

def backup(db):
    _,obj=read(db)
    files={'sources/'+k:v for k,v in db.execute('select name,workbook from source order by rowid')}
    return pack(dict(files,**{'rate.xlsx':rates(db),'workspace-v4.json':encode(obj)}))

def ledger(db):
    data=io.StringIO();w=csv.writer(data)
    w.writerow(['Invoice','Tracking','Type','Package','Prior SGD','Current SGD','Expected SGD','New Gap SGD','Calculation'])
    for row, in db.execute('select item from audit_items order by id'):
        w.writerow(["'"+v if isinstance(v,str) and v.startswith(('=','+','-','@')) else v for v in json.loads(row)])
    return data.getvalue().encode('utf-8-sig')

def mutate(db,op,payload,expected):
    """Apply one versioned change. The caller commits on success or rolls back on error."""
    db.execute('BEGIN IMMEDIATE')
    rev,obj=read(db)
    require(rev==expected,'Another window changed this workspace. Reload before continuing.')
    if op=='save':
        update=json.loads(payload)
        require(0<=update['user']<4,'Invalid user')
        require([c['id'] for c in update['cases']]==[c['id'] for c in obj['cases']],'Case list changed, reload first')
        for field in ('user','cases','history'):obj[field]=update[field]
    elif op=='clear':
        obj=empty(obj['user'],obj['registry'])
        db.execute('delete from source');db.execute('delete from audit_items')
    elif op in ('carrier','contract','rates'):
        require(obj['user']<2,'Switch to an approver first.')
        if op=='carrier':
            add_carrier(obj['registry'],json.loads(payload))
        else:
            if op=='rates':
                require(not obj['imports'],'Use Add Contract to keep your audit history.')
                checked=parse(payload,None,True)
                require(set(IDS)<=set(c['carrier_id'] for c in checked['contracts'])<={r['id'] for r in obj['registry']},'Check registered carriers')
            else:
                current=parse(rates(db),None,True)
                updated=add_contract(current,payload,obj['registry'])
                payload=rate_book(updated)
                checked=parse(payload,None,True)
                # Historical audit groups and existing claims must survive a renewal unchanged.
                if obj['imports']:
                    maps=registry_maps(obj['registry'])
                    previous={k:parse(v,maps) for k,v in db.execute('select name,workbook from source order by rowid')}
                    try:check,rows=audit(previous,checked,obj['cases'],list(maps))
                    except ValueError as err:raise ValueError('This change affects historical audits. Use a later start date. '+str(err)) from err
                    old=[json.loads(x) for x, in db.execute('select item from audit_items order by id')]
                    require(rows==old and len(check['cases'])==len(obj['cases']),'The proposed contract would reprice historical transactions. Choose a later start date.')
            db.execute('update config set workbook=? where name="rates"',(payload,))
    elif op in ('audit','restore','rehearse'):
        if op=='rehearse':payload=(ROOT/'config/Presentation.zip').read_bytes()
        if op in ('restore','rehearse'):
            contents=unpack(payload)
            require('workspace-v4.json' in contents,'Choose a ParcelGuard v4 snapshot')
            body=contents['workspace-v4.json'].decode('utf8')
            obj=json.loads(body)
            require(isinstance(obj.get('periods'),list) and 0<=obj['user']<4,'Invalid snapshot')
            db.execute('delete from source')
            db.execute('update config set workbook=? where name="rates"',(contents['rate.xlsx'],))
            additions={k[8:]:v for k,v in contents.items() if k.startswith('sources/')}
        else:
            additions=unpack(payload)
            require(additions,'Select invoice and shipping files')
            obj['imports'].insert(0,dict(names=list(additions),time=datetime.now().strftime('%Y-%m-%d %H:%M'),user=obj['user']))
        maps=registry_maps(obj['registry'])
        tables=parse(rates(db),maps,True)
        for name,data in additions.items():
            require(re.fullmatch(r'[\w .,()\-]+\.xlsx',name,re.I) and len(data)<15_000_000,'Unsupported file name or size')
            require(not db.execute('select 1 from source where name=?',(name,)).fetchone(),'Already imported: '+name)
            db.execute('insert into source values (?,?)',(name,data))
        files={}
        for name,xlsx in db.execute('select name,workbook from source order by rowid'):
            try:files[name]=parse(xlsx,maps)
            except Exception as exc:raise ValueError(name+' · '+str(exc)) from exc
        db.execute('delete from audit_items')
        if files:
            result,rows=audit(files,tables,obj['cases'],list(maps),obj.get('label')=='Demo')
            obj.update(result)
            db.executemany('insert into audit_items(item) values (?)',((encode(row),) for row in rows))
        else:obj=empty(obj['user'],obj['registry'])
    else:raise ValueError('Unsupported command')
    save(db,rev,obj)
    return rev+1

