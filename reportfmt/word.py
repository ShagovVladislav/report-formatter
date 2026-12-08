import os
import shutil
import subprocess
import tempfile
import json
import copy
from zipfile import ZipFile
from lxml import etree as E
from pathlib import Path
from .engine import ROOT,process,NS,W


def refresh_word(path, pdf=False, rules_path=None):
    """Refresh only a generated output, staging changes until Word finishes successfully."""
    if os.name != 'nt': raise RuntimeError('Обновление через Microsoft Word доступно в Windows.')
    path = Path(path).resolve()
    with tempfile.TemporaryDirectory(prefix='report-word-') as tmp:
        staged = Path(tmp)/path.name; shutil.copy2(path, staged)
        target_pdf = staged.with_suffix('.pdf');cache=Path(tmp)/'pages.json'
        command = ['powershell.exe','-NoProfile','-ExecutionPolicy','Bypass','-File',str(ROOT/'word_refresh.ps1'),
                   '-DocumentPath',str(staged)]
        result = subprocess.run(command,capture_output=True,timeout=120)
        if result.returncode:
            raise RuntimeError(result.stderr.decode('utf-8',errors='replace') or 'Не удалось обновить документ в Word.')
        # Word can remove explicit properties that repeat its style defaults. Reapply the profile,
        # then render read-only so the final saved DOCX is also idempotent under our checker.
        normalized=Path(tmp)/'normalized.docx'
        process(staged,normalized,rules_path)
        command = ['powershell.exe','-NoProfile','-ExecutionPolicy','Bypass','-File',str(ROOT/'word_refresh.ps1'),
                   '-DocumentPath',str(normalized),'-Mode','Render','-CachePath',str(cache)]
        if pdf:command += ['-PdfPath',str(target_pdf)]
        result=subprocess.run(command,capture_output=True,timeout=120)
        if result.returncode:raise RuntimeError(result.stderr.decode('utf-8',errors='replace'))
        pages=json.loads(cache.read_text(encoding='utf-8-sig'))['bookmarks'] or {}
        with ZipFile(normalized) as z:infos=z.infolist();parts={i.filename:z.read(i.filename) for i in infos}
        tree=E.fromstring(parts['word/document.xml'])
        for link in tree.xpath('.//w:hyperlink[@w:anchor]',namespaces=NS):
            key=link.get(W+'anchor')
            if key in pages:
                leaves=link.xpath('.//w:t',namespaces=NS)
                if leaves and (leaves[-1].text or '').isdigit():leaves[-1].text=str(pages[key])
        parts['word/document.xml']=E.tostring(tree,encoding='UTF-8',xml_declaration=True,standalone=True)
        with ZipFile(normalized,'w') as z:
            for info in infos:z.writestr(copy.deepcopy(info),parts[info.filename])
        shutil.copy2(normalized,path)
        if pdf: shutil.copy2(target_pdf,path.with_suffix('.pdf'))
    return path.with_suffix('.pdf') if pdf else path
