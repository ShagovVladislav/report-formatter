import json
import tempfile
import threading
import time
import unittest
from pathlib import Path
from urllib.request import Request,urlopen
from urllib.error import HTTPError
from reportfmt.engine import ROOT
from reportfmt.web import Application,make_server,safe_relative
from reportfmt.markdown import pandoc_path


def form(fields,files):
    boundary='report-test-boundary';body=bytearray()
    for key,value in fields.items():
        body.extend(f'--{boundary}\r\nContent-Disposition: form-data; name="{key}"\r\n\r\n{value}\r\n'.encode())
    for key,name,data in files:
        body.extend(f'--{boundary}\r\nContent-Disposition: form-data; name="{key}"; filename="{name}"\r\nContent-Type: application/octet-stream\r\n\r\n'.encode());body.extend(data);body.extend(b'\r\n')
    body.extend(f'--{boundary}--\r\n'.encode());return bytes(body),'multipart/form-data; boundary='+boundary


class WebTests(unittest.TestCase):
    def setUp(self):
        self.temp=tempfile.TemporaryDirectory();self.app=Application(Path(self.temp.name))
        self.server=make_server(self.app);self.url=f'http://127.0.0.1:{self.server.server_port}'
        self.thread=threading.Thread(target=self.server.serve_forever,daemon=True);self.thread.start()
    def tearDown(self):
        self.server.shutdown();self.server.server_close();self.app.pool.shutdown();self.thread.join();self.temp.cleanup()
    def request(self,path,data=None,headers=None):
        with urlopen(Request(self.url+path,data=data,headers=headers or {}),timeout=10) as response:return response.read()
    def wait(self,identifier):
        deadline=time.monotonic()+60
        while time.monotonic()<deadline:
            job=json.loads(self.request('/api/jobs/'+identifier))
            if job['status'] in ('done','error'):return job
            time.sleep(.05)
        self.fail('Job timed out')
    def test_files_are_processed_and_downloaded(self):
        from docx import Document
        from io import BytesIO
        doc=Document();doc.add_heading('ВВЕДЕНИЕ',1);doc.add_paragraph('Число 0.12345.')
        buffer=BytesIO();doc.save(buffer);source=buffer.getvalue()
        for mode in ('check','fix'):
            payload,ctype=form({'mode':mode},[('document','отчёт.docx',source)])
            identifier=json.loads(self.request('/api/jobs',payload,{'Content-Type':ctype,'X-App-Token':self.app.token}))['id']
            job=self.wait(identifier);self.assertEqual(job['status'],'done',job)
            self.assertEqual((self.app.root/'output'/'web'/identifier/'input'/'отчёт.docx').read_bytes(),source)
            self.assertEqual(any(f['name'].endswith('.docx') for f in job['files']),mode=='fix')
            for f in job['files']:self.assertTrue(self.request(f['url']))
            if mode=='fix':self.assertEqual(job['needs_fixes'],0)
    def test_build_with_assets_and_structured_sources(self):
        try:pandoc_path()
        except RuntimeError:self.skipTest('Pandoc missing')
        files=[('document','report.md',(ROOT/'examples/report.md').read_bytes()),('sources','sources.json',(ROOT/'examples/sources.json').read_bytes()),('asset','gradient.png',(ROOT/'examples/gradient.png').read_bytes())]
        payload,ctype=form({'mode':'build','cover':'1'},files)
        identifier=json.loads(self.request('/api/jobs',payload,{'Content-Type':ctype,'X-App-Token':self.app.token}))['id']
        job=self.wait(identifier);self.assertEqual(job['status'],'done',job);self.assertEqual(job['needs_fixes'],0)
    def test_foreign_requests_and_traversal_rejected(self):
        payload,ctype=form({'mode':'fix'},[])
        with self.assertRaises(HTTPError) as error:self.request('/api/jobs',payload,{'Content-Type':ctype})
        self.assertEqual(error.exception.code,403)
        with self.assertRaises(HTTPError):self.request('/api/jobs',payload,{'Content-Type':ctype,'X-App-Token':self.app.token,'Origin':'https://example.com'})
        for name in ['../outside','C:/outside','/absolute','folder/../outside','CON.txt']:
            with self.assertRaises(ValueError,msg=name):safe_relative(name)
        page=self.request('/');self.assertIn(self.app.token.encode(),page)
