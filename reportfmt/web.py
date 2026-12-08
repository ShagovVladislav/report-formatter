"""Loopback-only browser UI. All documents and generated files stay on this computer."""
from __future__ import annotations

import json
import mimetypes
import os
import re
import secrets
import threading
import webbrowser
from concurrent.futures import ThreadPoolExecutor
from email import policy
from email.parser import BytesParser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path, PurePosixPath
from urllib.parse import urlsplit, unquote, quote
from urllib.request import urlopen

from .engine import ROOT, process, write_report, load_rules

MAX_UPLOAD = 100 * 1024 * 1024
STATIC = Path(__file__).with_name('static')


def safe_relative(name):
    value=PurePosixPath(name.replace('\\','/'))
    if value.is_absolute() or any(p in ('..','') or ':' in p for p in value.parts) or not value.parts:
        raise ValueError('Недопустимый путь вложения.')
    if any(p.rstrip(' .')!=p or re.match(r'^(CON|PRN|AUX|NUL|COM\d|LPT\d)(\.|$)',p,re.I) for p in value.parts):
        raise ValueError('Недопустимое имя файла.')
    return Path(*value.parts)


def multipart(content_type, body):
    if not content_type.startswith('multipart/form-data;') or '\r' in content_type or '\n' in content_type:
        raise ValueError('Нужна форма с файлами.')
    message=BytesParser(policy=policy.default).parsebytes(
        ('Content-Type: '+content_type+'\r\nMIME-Version: 1.0\r\n\r\n').encode()+body)
    if not message.is_multipart():raise ValueError('Не удалось прочитать загруженные файлы.')
    fields={};files=[]
    for part in message.iter_parts():
        name=part.get_param('name',header='content-disposition')
        data=part.get_payload(decode=True) or b''
        filename=part.get_filename()
        if filename is not None:
            if filename:files.append((name,filename,data))
        else:fields[name]=data.decode('utf-8')
    return fields,files


class Application:
    def __init__(self,root=ROOT):
        self.root=Path(root);self.token=secrets.token_urlsafe(32)
        self.jobs={};self.lock=threading.Lock();self.pool=ThreadPoolExecutor(max_workers=1)

    def submit(self,fields,files):
        mode=fields.get('mode','fix')
        if mode not in ('check','fix','build'):raise ValueError('Неизвестная операция.')
        main=[f for f in files if f[0]=='document']
        if len(main)!=1:raise ValueError('Выберите один отчёт DOCX или Markdown.')
        name=safe_relative(main[0][1]).name
        if Path(name).suffix.lower() not in (('.md','.markdown') if mode=='build' else ('.docx',)):
            raise ValueError('Для сборки нужен Markdown, для проверки и исправления — DOCX.')
        identifier=secrets.token_hex(12);base=self.root/'output'/'web'/identifier
        uploads=base/'input';uploads.mkdir(parents=True)
        source=uploads/name;source.write_bytes(main[0][2]);refs=None;rules=None
        seen={source.resolve()}
        try:
            for kind,filename,data in files:
                if kind=='document':continue
                if kind not in ('sources','rules','asset'):raise ValueError('Неизвестное вложение.')
                if kind in ('sources','rules'):
                    target=base/(kind+'.json')
                    if kind=='sources':refs=target
                    else:rules=target
                else:
                    target=uploads/safe_relative(filename)
                if target.resolve() in seen:raise ValueError('Повторяющееся имя вложения: '+filename)
                seen.add(target.resolve());target.parent.mkdir(parents=True,exist_ok=True);target.write_bytes(data)
            load_rules(rules)
            if refs:json.loads(refs.read_text(encoding='utf-8-sig'))
        except Exception:
            # Keep uploads on disk only inside this run; never touch users' originals.
            raise
        job={'id':identifier,'status':'queued','name':name,'mode':mode,'message':'В очереди', 'files':[]}
        with self.lock:self.jobs[identifier]=job
        self.pool.submit(self.run,job,base,source,rules,refs,fields)
        return identifier

    def run(self,job,base,source,rules,refs,fields):
        def update(**values):
            with self.lock:job.update(values)
        try:
            update(status='running',message='Проверяю оформление' if job['mode']=='check' else 'Оформляю документ')
            output=base/(source.stem+'_оформлено.docx')
            if job['mode']=='build':
                from .markdown import build_markdown
                result=build_markdown(source,output,rules,refs,fields.get('cover','1')=='1')
            else:result=process(source,None if job['mode']=='check' else output,rules)
            if job['mode']!='check' and (fields.get('word')=='1' or fields.get('pdf')=='1'):
                update(message='Обновляю содержание в Microsoft Word')
                try:
                    from .word import refresh_word
                    refresh_word(output,fields.get('pdf')=='1',rules)
                    checked=process(output,rules_path=rules)
                    result.update(remaining=[i for i in checked['issues'] if i['code']!='fields'],
                                  needs_fixes=checked['needs_fixes'],errors=checked['errors'],word_refreshed=True)
                except Exception as error:
                    result.setdefault('remaining',[]).append({'kind':'warning','code':'word','message':str(error),'location':''})
            report=write_report(result,base/'проверка')
            artifacts=[report,report.with_suffix('.json')]
            if result['output']:artifacts.insert(0,output)
            if output.with_suffix('.pdf').exists():artifacts.insert(1,output.with_suffix('.pdf'))
            files=[{'name':p.name,'url':f'/files/{job["id"]}/{quote(p.name)}','size':p.stat().st_size}for p in artifacts]
            update(status='done',message='Проверка завершена' if job['mode']=='check' else 'Документ готов',
                   needs_fixes=result['needs_fixes'],errors=result['errors'],
                   issues=result.get('remaining',result['issues']),changes=result['issues'],files=files)
        except Exception as error:update(status='error',message=str(error))

    def status(self,identifier):
        with self.lock:
            if identifier not in self.jobs:return None
            return json.loads(json.dumps(self.jobs[identifier]))


def make_server(app,port=0):
    class Handler(BaseHTTPRequestHandler):
        def log_message(self,*args):pass
        def valid_host(self):return self.headers.get('Host')==f'127.0.0.1:{self.server.server_port}'
        def send_data(self,data,content_type='application/json; charset=utf-8',status=200,filename=None):
            self.send_response(status);self.send_header('Content-Type',content_type)
            self.send_header('Content-Length',str(len(data)));self.send_header('Cache-Control','no-store')
            self.send_header('X-Content-Type-Options','nosniff')
            self.send_header('Content-Security-Policy',"default-src 'self'; style-src 'self'; script-src 'self'; connect-src 'self'; img-src 'self' data:; frame-ancestors 'none'; base-uri 'none'")
            if filename:self.send_header('Content-Disposition',"attachment; filename*=UTF-8''"+quote(filename))
            self.end_headers();self.wfile.write(data)
        def json(self,value,status=200):self.send_data(json.dumps(value,ensure_ascii=False).encode(),status=status)
        def do_GET(self):
            if not self.valid_host():self.json({'error':'Неверный адрес приложения.'},403);return
            route=urlsplit(self.path).path
            if route=='/health':self.json({'app':'report_formatter','root':str(app.root.resolve())});return
            if route=='/':
                page=(STATIC/'index.html').read_text(encoding='utf-8').replace('__TOKEN__',app.token)
                self.send_data(page.encode(),'text/html; charset=utf-8');return
            if route in ('/app.js','/style.css'):
                self.send_data((STATIC/route[1:]).read_bytes(),'text/javascript; charset=utf-8' if route.endswith('.js') else 'text/css; charset=utf-8');return
            if route=='/api/rules':self.json(load_rules());return
            if route.startswith('/api/jobs/'):
                value=app.status(route.rsplit('/',1)[1]);self.json(value or {'error':'Операция не найдена.'},200 if value else 404);return
            parts=route.split('/')
            if len(parts)==4 and parts[1]=='files':
                job=app.status(parts[2]);name=unquote(parts[3])
                if job and any(f['name']==name for f in job['files']):
                    path=app.root/'output'/'web'/parts[2]/name
                    self.send_data(path.read_bytes(),mimetypes.guess_type(name)[0] or 'application/octet-stream',filename=name);return
            self.json({'error':'Страница не найдена.'},404)
        def do_POST(self):
            origin=self.headers.get('Origin')
            if not self.valid_host() or self.headers.get('X-App-Token')!=app.token or (origin and origin!=f'http://127.0.0.1:{self.server.server_port}'):
                self.json({'error':'Откройте приложение через его ярлык.'},403);return
            route=urlsplit(self.path).path
            if route=='/api/shutdown':
                self.json({'ok':True});threading.Thread(target=self.server.shutdown,daemon=True).start();return
            if route!='/api/jobs':self.json({'error':'Неизвестная операция.'},404);return
            try:
                length=int(self.headers.get('Content-Length','0'))
                if not 0<length<=MAX_UPLOAD:raise ValueError('Общий размер файлов должен быть от 1 байта до 100 МБ.')
                fields,files=multipart(self.headers.get('Content-Type',''),self.rfile.read(length))
                identifier=app.submit(fields,files);self.json({'id':identifier},202)
            except (ValueError,KeyError,OSError) as error:self.json({'error':str(error)},400)
    return ThreadingHTTPServer(('127.0.0.1',port),Handler)


def launch(port=8765,open_browser=True):
    state=ROOT/'work'/'web-server.json';state.parent.mkdir(parents=True,exist_ok=True)
    if state.exists():
        try:
            previous=json.loads(state.read_text(encoding='utf-8'));url=previous['url']
            if urlsplit(url).hostname!='127.0.0.1':raise ValueError('Invalid loopback address')
            with urlopen(url+'/health',timeout=1) as response:health=json.load(response)
            if health.get('app')=='report_formatter' and health.get('root')==str(ROOT.resolve()):
                if open_browser:webbrowser.open(url)
                return
        except (OSError,ValueError,KeyError):pass
    app=Application()
    try:server=make_server(app,port)
    except OSError:server=make_server(app,0)
    url=f'http://127.0.0.1:{server.server_port}'
    state.write_text(json.dumps({'url':url,'pid':os.getpid()}),encoding='utf-8')
    if open_browser:threading.Timer(.5,lambda:webbrowser.open(url)).start()
    try:server.serve_forever()
    except KeyboardInterrupt:pass
    finally:
        server.server_close();app.pool.shutdown(wait=True)
        if state.exists() and json.loads(state.read_text(encoding='utf-8')).get('pid')==os.getpid():state.unlink()
