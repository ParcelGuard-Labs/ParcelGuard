"""Launch the local application. Bind only to loopback, with no external web service."""
from pathlib import Path
from http.server import BaseHTTPRequestHandler,ThreadingHTTPServer
import argparse,sqlite3,webbrowser,sys,threading,tempfile,json,traceback
from contextlib import closing
from backend.workspace import ROOT,initialize,view,mutate,encode,backup,ledger,rates,pack,require
from backend.registry import invoice_book, mapping_book, rate_book, template_contract, read_layout

def build():
    return (ROOT/'ParcelGuard.html').read_bytes()

class Handler(BaseHTTPRequestHandler):
    def send(self,data,kind='application/json',name=None,status=200):
        self.send_response(status)
        self.send_header('Content-Type',kind)
        self.send_header('Content-Length',str(len(data)))
        self.send_header('Cache-Control','no-store')
        self.send_header('X-Content-Type-Options','nosniff')
        self.send_header('X-Frame-Options','DENY')
        if name:self.send_header('Content-Disposition','attachment; filename="'+name+'"')
        self.end_headers();self.wfile.write(data)

    def json(self,obj,status=200):self.send(encode(obj).encode('utf8'),status=status)
    def do_GET(self):self.request_api(False)
    def do_POST(self):self.request_api(True)
    def request_api(self,post):
        try:
            host='127.0.0.1:'+str(self.server.server_port)
            require(self.headers.get('Host')==host,'Use the address printed by ParcelGuard.')
            path=self.path.split('?')[0]
            if not post and path in ['/','/ParcelGuard.html']:
                return self.send(self.server.html,'text/html; charset=utf-8')
            if path=='/favicon.ico':return self.send(b'','image/x-icon',status=204)
            with closing(sqlite3.connect(self.server.database,timeout=60)) as db:
                if post:
                    require(self.headers.get('X-ParcelGuard')=='4' and self.headers.get('Origin','http://'+host)=='http://'+host,'Invalid local request')
                    n=int(self.headers.get('Content-Length','0'))
                    require(0<=n<=100_000_000,'Upload limit is 100 MB')
                    data=self.rfile.read(n)
                    if path=='/layout':return self.json(read_layout(data))
                    with db:rev=mutate(db,path[1:],data,int(self.headers['X-Revision']))
                    return self.json(dict(revision=rev))
                if path=='/state':return self.json(view(db))
                if path=='/backup':return self.send(backup(db),'application/zip','ParcelGuard_Workspace.zip')
                if path=='/ledger':return self.send(ledger(db),'text/csv; charset=utf-8','Audit_Trace.csv')
                if path=='/rates':return self.send(rates(db),'application/octet-stream','Rate_Config.xlsx')
                if path=='/Shipping_Records.xlsx':
                    return self.send((ROOT/'templates/Shipping_Records.xlsx').read_bytes(),'application/octet-stream','Shipping_Records.xlsx')
                if path.endswith('.xlsx'):
                    obj=view(db)
                    if path=='/Template_Mapping.xlsx':return self.send(mapping_book(obj['registry']),'application/octet-stream',path[1:])
                    if path.startswith('/Contract_'):
                        cid=path[10:-5]
                        return self.send(rate_book(template_contract(obj,cid)),'application/octet-stream',path[1:])
                    if path.endswith('_Invoice.xlsx'):
                        cid=path[1:-13]
                        return self.send(invoice_book(next(t for t in obj['registry'] if t['id']==cid)),'application/octet-stream',path[1:])
                self.json({'error':'Unknown path'},404)
        except (BrokenPipeError,ConnectionResetError):pass
        except Exception as err:
            self.json(dict(error=str(err)[:450] or 'Invalid workbook or workspace'),400)

if __name__=='__main__':
    a=argparse.ArgumentParser()
    a.add_argument('--db',type=Path,default=ROOT/'database'/'ParcelGuard.db')
    a.add_argument('--port',type=int,default=8764)
    a.add_argument('--no-browser',action='store_true')
    args=a.parse_args()
    initialize(args.db)
    try:server=ThreadingHTTPServer(('127.0.0.1',args.port),Handler)
    except OSError:server=ThreadingHTTPServer(('127.0.0.1',0),Handler)
    server.database=args.db;server.html=build()
    url=f'http://127.0.0.1:{server.server_port}/ParcelGuard.html'
    print('ParcelGuard 4.1 · Keep this window open. Ctrl+C stops the server.\n'+url,flush=True)
    if not args.no_browser:webbrowser.open(url)
    try:server.serve_forever()
    except KeyboardInterrupt:pass
    finally:server.server_close()

