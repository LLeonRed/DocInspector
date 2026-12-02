"""Local-only browser UI; no Tkinter or external web dependencies."""
import json, secrets, webbrowser, threading, hmac, mimetypes
from pathlib import Path
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import urlparse
from concurrent.futures import ThreadPoolExecutor
from rules import (CATEGORIES, LABELS, NUMBER, choices, defaults, display, clean,
                   for_format, without_structure, save_json)
from engine import sample_snapshot, check, fix, next_output, require_rules
import os, subprocess, sys
from data_checks import ALLOWED

ROOT = Path(__file__).resolve().parent
EXTS = {'.docx','.xlsx','.pdf'}
FONTS = ['Times New Roman','Arial','Calibri','Cambria','Aptos','Verdana','Georgia','Tahoma','Courier New','Consolas','Segoe UI','Garamond','Trebuchet MS','Comic Sans MS']

def fonts():
    found = set(FONTS)
    try:
        if sys.platform == 'win32':
            import winreg
            with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE,r'SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts') as key:
                for i in range(winreg.QueryInfoKey(key)[1]):
                    name = winreg.EnumValue(key,i)[0].split(' (')[0]
                    found.add(name)
        else:
            out = subprocess.check_output(['fc-list',':','family'],text=True,timeout=2)
            found.update(x.strip() for line in out.splitlines() for x in line.split(',') if x.strip())
    except (OSError, subprocess.SubprocessError): pass
    return sorted(found,key=str.casefold)

def config():
    return {'categories':{c:{'label':label,'fields':[{'key':k,'label':LABELS[k],'choices':[{'value':v,'label':l} for v,l in choices(c,k).items()]} for k in keys]} for c,(label,keys) in CATEGORIES.items()},'labels':LABELS,'defaults':defaults(),'fonts':fonts(),'number_formats':NUMBER,'home':str(Path.home()),'data_types':ALLOWED}

def browse(path,kind):
    p=Path(path or Path.home()).expanduser().resolve()
    if not p.is_dir(): raise ValueError('Папка не найдена: '+str(p))
    entries=[]
    for child in sorted(p.iterdir(),key=lambda x:x.name.casefold()):
        try:
            if child.name.startswith('.') or child.name.startswith('~$'):continue
            if child.is_dir():entries.append({'name':child.name,'path':str(child),'dir':True})
            elif child.is_file() and child.suffix.lower() in ({'.json'} if kind=='json' else EXTS):entries.append({'name':child.name,'path':str(child),'dir':False})
        except OSError:continue
    drives=[f'{chr(i)}:\\' for i in range(65,91) if Path(f'{chr(i)}:\\').exists()] if os.name=='nt' else ['/']
    return {'path':str(p),'parent':str(p.parent),'entries':sorted(entries,key=lambda x:not x['dir']),'drives':drives}

def open_path(path):
    p=Path(path).resolve()
    if not p.is_file():raise ValueError('Файл не найден.')
    if sys.platform=='win32':os.startfile(str(p))
    else:subprocess.Popen(['open' if sys.platform=='darwin' else 'xdg-open',str(p)])

class LocalServer(ThreadingHTTPServer):
    daemon_threads=True
    def __init__(self, address=('127.0.0.1',0)):
        self.token=secrets.token_urlsafe(32)
        self.pool=ThreadPoolExecutor(max_workers=1)
        self.jobs={}; self.lock=threading.Lock()
        super().__init__(address,Handler)
    def server_close(self):
        self.pool.shutdown(wait=True);super().server_close()
    @property
    def url(self):return f'http://127.0.0.1:{self.server_port}/?key={self.token}'
    def api(self, route, a):
        if route=='config': return config()
        if route=='browse': return browse(a.get('path'),a.get('kind'))
        if route=='sample': return sample_snapshot(a['path'],tuple(a['token']) if a.get('token') else None)
        if route=='profile': return without_structure(json.loads(Path(a['path']).read_text(encoding='utf-8-sig')))
        if route=='open': open_path(a['path']);return True
        if route=='start':
            p=Path(a['path']).expanduser().resolve(); sample=a.get('sample'); profile=clean(a['profile'])
            if not p.is_file():raise ValueError('Выберите существующий документ.')
            if sample:
                sp=Path(sample).resolve()
                if p==sp or p.suffix.lower()!=sp.suffix.lower():raise ValueError('Образец должен быть отдельным файлом того же формата.')
                fresh=sample_snapshot(sp,tuple(a['token']) if a.get('token') else None)
                if fresh is not None:return {'refresh':fresh}
            else:profile=without_structure(profile)
            profile=for_format(profile,p.suffix.lower());require_rules(profile)
            pdf=bool(a.get('fix') and p.suffix.lower()=='.pdf'); correct=bool(a.get('fix') and not pdf)
            with self.lock:
                if any(not f.done() for f in self.jobs.values()):raise ValueError('Другая проверка уже выполняется.')
                self.jobs.clear();ident=secrets.token_hex(12)
                self.jobs[ident]=self.pool.submit(fix,p,next_output(p),profile) if correct else self.pool.submit(check,p,profile)
            return {'job':ident,'pdf':pdf}
        if route=='poll':
            with self.lock:f=self.jobs.get(a['job'])
            if f is None:raise ValueError('Задача не найдена.')
            return {'done':True,'result':f.result()} if f.done() else {'done':False}
        raise ValueError('Неизвестный запрос.')

class Handler(BaseHTTPRequestHandler):
    def log_message(self,*args):pass
    def respond(self,status,raw,typ):
        self.send_response(status);self.send_header('Content-Type',typ);self.send_header('Content-Length',str(len(raw)));self.send_header('Cache-Control','no-store');self.send_header('X-Content-Type-Options','nosniff');self.send_header('Referrer-Policy','no-referrer');self.send_header('Content-Security-Policy',"default-src 'self'; style-src 'self'; script-src 'self'; img-src 'self' data:; connect-src 'self'; frame-ancestors 'none'; base-uri 'none'");self.end_headers();self.wfile.write(raw)
    def json(self,status,obj):self.respond(status,json.dumps(obj,ensure_ascii=False).encode(),'application/json; charset=utf-8')
    def valid_host(self):return self.headers.get('Host')==f'127.0.0.1:{self.server.server_port}'
    def do_GET(self):
        if not self.valid_host():self.send_error(403);return
        path=urlparse(self.path).path; names={'/':'index.html','/style.css':'style.css','/app.js':'app.js'}
        if path not in names:self.send_error(404);return
        p=ROOT/'webui'/names[path];self.respond(200,p.read_bytes(),mimetypes.guess_type(p)[0]+'; charset=utf-8')
    def do_POST(self):
        if not self.valid_host() or not hmac.compare_digest(self.headers.get('X-DocInspector-Key',''),self.server.token):self.json(403,{'error':'Нет доступа. Откройте ссылку из терминала.'});return
        try:
            size=int(self.headers.get('Content-Length','0'))
            if not 0<size<=8_000_000:raise ValueError('Недопустимый размер запроса.')
            route=urlparse(self.path).path.removeprefix('/api/');a=json.loads(self.rfile.read(size));self.json(200,{'data':self.server.api(route,a)})
        except Exception as e:self.json(400,{'error':str(e)})

def launch():
    with LocalServer() as server:
        print('DocInspector v1.4 | Локальный интерфейс',flush=True)
        print(server.url,flush=True);print('Для выхода остановите программу в терминале (Ctrl+C).',flush=True)
        webbrowser.open(server.url)
        try:server.serve_forever()
        except KeyboardInterrupt:pass
