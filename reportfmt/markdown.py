"""Markdown -> Pandoc AST -> DOCX -> the same report rules as existing DOCX."""
from __future__ import annotations

import copy
import hashlib
import json
import shutil
import subprocess
import tempfile
from zipfile import ZipFile
from lxml import etree as E
from datetime import datetime
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

from .engine import ROOT, NS, load_rules, process
from .references import record_text


def pandoc_path():
    found = shutil.which('pandoc')
    if found: return found
    try:
        import pypandoc
        return pypandoc.get_pandoc_path()
    except (ImportError, OSError):
        raise RuntimeError('Pandoc не найден. Установите зависимости из requirements.txt или добавьте Pandoc в PATH.') from None


def invoke(args, **kw):
    proc = subprocess.run([pandoc_path(), *args], capture_output=True, timeout=120, **kw)
    if proc.returncode:
        raise RuntimeError(proc.stderr.decode('utf-8', errors='replace'))
    return proc.stdout


def make_reference(path, rules):
    path = Path(path); path.parent.mkdir(parents=True, exist_ok=True)
    path.write_bytes(invoke(['--print-default-data-file', 'reference.docx']))
    doc = Document(path)
    for s in doc.styles:
        if s.type == 1:
            s.font.name = rules['font']; s.font.size = Pt(rules['body_pt']); s.font.color.rgb = None
            pf = s.paragraph_format
            pf.space_before = Pt(0); pf.space_after = Pt(0); pf.line_spacing = rules['body_line']
    for name in ['Normal', 'Body Text', 'First Paragraph']:
        if name in doc.styles:
            doc.styles[name].paragraph_format.first_line_indent = Cm(rules['first_line_cm'])
    for n in range(1, 4):
        style = doc.styles[f'Heading {n}']; style.font.bold = True
        style.paragraph_format.keep_with_next = True
        style.paragraph_format.first_line_indent = Cm(0 if n == 1 else rules['first_line_cm'])
        style.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER if n == 1 else WD_ALIGN_PARAGRAPH.LEFT
        style.paragraph_format.page_break_before = n == 1
    for section in doc.sections:
        section.page_width = Cm(21); section.page_height = Cm(29.7)
        for key, value in rules['margins_cm'].items(): setattr(section, f'{key}_margin', Cm(value))
        section.footer_distance = Cm(1.25)
        p = section.footer.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.first_line_indent = Cm(0)
        field = OxmlElement('w:fldSimple'); field.set(qn('w:instr'), 'PAGE')
        p._p.append(field)
    doc.save(path)


def plain_meta(value):
    if not isinstance(value, dict): return str(value)
    if value.get('t') == 'MetaString': return value['c']
    if value.get('t') in ['Str', 'Code']: return value['c'] if value['t'] == 'Str' else value['c'][1]
    if value.get('t') in ['Space', 'SoftBreak', 'LineBreak']: return ' '
    c = value.get('c', '')
    return ''.join(plain_meta(x) for x in c) if isinstance(c, list) else str(c)


def add_cover(path, metadata, rules):
    def meta(key, default=''):
        return plain_meta(metadata[key]) if key in metadata else default
    number, title = meta('lab-number'), meta('lab-title')
    if not number or not title:
        raise ValueError('Для титула укажите в YAML lab-number и lab-title или выберите «Без титула».')
    cfg = rules['cover']; cover = Document()
    entries = [(cfg['ministry'], 'center')]
    entries += [(line, 'center') for line in cfg['institution'].splitlines()]
    entries += [('', 'center'), (cfg['institute'], 'center'), (cfg['department'], 'center')]
    entries += [('', 'center')] * 6
    entries += [(f'ОТЧЁТ ПО ЛАБОРАТОРНОЙ РАБОТЕ {number}', 'center'), (title, 'center')]
    entries += [('', 'left')] * 2
    entries += [(f"Преподаватель: {meta('teacher', cfg['teacher'])}", 'left'),
                (f"Студент гр. {meta('group', cfg['group'])}:", 'left'), (meta('student', cfg['student']), 'left')]
    entries += [('', 'center')] * 6
    entries += [(meta('city', cfg['city']), 'center'), (meta('year', str(datetime.now().year)), 'center')]
    for value, alignment in entries:
        p = cover.add_paragraph(); pf = p.paragraph_format
        pf.first_line_indent = Cm(0); pf.space_before = Pt(0); pf.space_after = Pt(0); pf.line_spacing = 1.5
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER if alignment == 'center' else WD_ALIGN_PARAGRAPH.LEFT
        run = p.add_run(value); run.font.name = rules['font']; run.font.size = Pt(rules['body_pt'])
    cover.add_page_break()
    doc = Document(path); body = doc.element.body
    for i, p in enumerate(cover.paragraphs): body.insert(i, copy.deepcopy(p._p))
    for section in doc.sections: section.different_first_page_header_footer = True
    doc.save(path)


def prepare_tables(path,rules):
    doc=Document(path)
    width=doc.sections[0].page_width-doc.sections[0].left_margin-doc.sections[0].right_margin
    for table in doc.tables:
        table.autofit=False
        count=len(table.columns)
        for column in table.columns:column.width=int(width/count)
        for row in table.rows:
            for cell in row.cells:cell.width=int(width/count)
        tw=table._tbl.tblPr.find(qn('w:tblW'))
        if tw is not None:tw.set(qn('w:type'),'dxa');tw.set(qn('w:w'),str(round(width/635)))
        borders=OxmlElement('w:tblBorders')
        for edge in ['top','left','bottom','right','insideH','insideV']:
            line=OxmlElement('w:'+edge)
            for key,value in {'val':'single','sz':'4','color':'808080'}.items():line.set(qn('w:'+key),value)
            borders.append(line)
        table._tbl.tblPr.append(borders)
    doc.save(path)


def resolve_citations(ast, references_path, rules=None):
    records = json.loads(Path(references_path).read_text(encoding='utf-8-sig'))
    if not isinstance(records, list): raise ValueError('Файл источников должен содержать JSON-массив.')
    ids = {x['id']: x for x in records}
    if len(ids) != len(records): raise ValueError('Повтор идентификатора источника.')
    order = []
    for block in ast['blocks']:
        if block.get('t')=='Header' and plain_meta({'c':block['c'][-1]}).upper() in ['СПИСОК ЛИТЕРАТУРЫ','СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ','БИБЛИОГРАФИЯ']:
            raise ValueError('При использовании JSON источников уберите ручной раздел библиографии: он будет добавлен автоматически.')

    def visit(value):
        if isinstance(value, dict) and value.get('t') == 'Cite':
            nums = []
            for citation in value['c'][0]:
                if citation.get('citationPrefix') or citation.get('citationSuffix') or citation.get('citationMode',{}).get('t')!='NormalCitation':
                    raise ValueError('Поддерживаются ссылки [@id] и [@id1; @id2]. Страницы и авторские формы ссылки укажите вручную после сборки.')
                key = citation['citationId']
                if key not in ids: raise ValueError(f'Нет источника {key!r}.')
                if ids[key].get('kind') == 'assignment': continue
                if key not in order: order.append(key)
                nums.append(order.index(key) + 1)
            return {'t': 'Str', 'c': '[' + ', '.join(map(str, dict.fromkeys(nums))) + ']'} if nums else {'t': 'Str', 'c': ''}
        if isinstance(value, dict): return {k: visit(v) for k,v in value.items()}
        if isinstance(value, list): return [visit(v) for v in value]
        return value
    ast['blocks'] = visit(ast['blocks'])
    if order:
        ast['blocks'].append({'t':'Header','c':[1,['references',[],[]],[{'t':'Str','c':'СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ'}]]})
        for i,key in enumerate(order,1):
            ast['blocks'].append({'t':'Para','c':[{'t':'Str','c':f'{i}. ' + record_text(ids[key],(rules or {}).get('bibliography_accessed'))}]})


def build_markdown(source, output, rules_path=None, references=None, cover=True, overwrite=False):
    source, output = Path(source).resolve(), Path(output).resolve()
    original_hash = hashlib.sha256(source.read_bytes()).hexdigest()
    if source == output or output.suffix.lower() != '.docx': raise ValueError('Результат должен быть отдельным DOCX.')
    if output.exists() and not overwrite: raise FileExistsError(output)
    rules = load_rules(rules_path)
    ast = json.loads(invoke(['--from=markdown+tex_math_dollars+pipe_tables', '--to=json', str(source)]))
    meta = copy.deepcopy(ast['meta'])
    for name in ('title','subtitle','author','date'): ast['meta'].pop(name,None)
    if references:
        resolve_citations(ast, references, rules)
    elif '"t": "Cite"' in json.dumps(ast):
        raise ValueError('Есть ссылки [@id], но не выбран JSON-файл источников.')
    def check_images(v):
        if isinstance(v,dict):
            if v.get('t')=='Image' and re_remote(v['c'][-1][0]):
                raise ValueError('Сохраните иллюстрации локально и укажите относительный путь в Markdown.')
            for x in v.values(): check_images(x)
        elif isinstance(v,list):
            for x in v: check_images(x)
    check_images(ast)
    output.parent.mkdir(parents=True,exist_ok=True)
    with tempfile.TemporaryDirectory(prefix='report-build-') as tmp:
        tmp = Path(tmp); reference = tmp/'reference.docx'; intermediate = tmp/'converted.docx'
        make_reference(reference,rules)
        invoke(['--from=json','--to=docx','--standalone','--toc','--toc-depth=2',
                '--metadata=lang:ru-RU','--metadata=toc-title:СОДЕРЖАНИЕ',
                '--reference-doc='+str(reference),'--resource-path='+str(source.parent),'-o',str(intermediate)],
               input=json.dumps(ast,ensure_ascii=False).encode('utf-8'),cwd=source.parent)
        def count_math(v):
            if isinstance(v,dict):return int(v.get('t')=='Math')+sum(count_math(x)for x in v.values())
            if isinstance(v,list):return sum(count_math(x)for x in v)
            return 0
        expected=count_math(ast['blocks'])
        with ZipFile(intermediate) as z:tree=E.fromstring(z.read('word/document.xml'))
        if len(tree.xpath('.//m:oMath',namespaces=NS))<expected:
            raise ValueError('Pandoc не смог представить часть формул в формате Word. Проверьте LaTeX; готовый файл не сохранён.')
        prepare_tables(intermediate,rules)
        if cover: add_cover(intermediate,meta,rules)
        result = process(intermediate,output,rules_path,overwrite)
    result['intermediate_sha256'] = result['source_sha256']
    result['source_sha256'] = original_hash
    result['input'] = str(source); result['mode'] = 'markdown'
    assert hashlib.sha256(source.read_bytes()).hexdigest() == original_hash
    return result


def re_remote(path):
    return path.lower().startswith(('http://','https://','ftp://','//'))
