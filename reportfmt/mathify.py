"""Recognize explicit math and scripts in text; keep code, links and citations intact."""
import copy
import io
import re
from functools import lru_cache
from zipfile import ZipFile
from lxml import etree as E
from .unicode_math import SUBS as UNICODE_SUBS, SUPS as UNICODE_SUPS

ATOM=r'(?:[A-Za-zΑ-ωА-Яа-яЁё]+|\d+(?:[.,]\d+)?)'
SUB=''.join(UNICODE_SUBS)
SUP=''.join(c for c in UNICODE_SUPS if c not in UNICODE_SUBS)
SCRIPT=re.compile(r'('+ATOM+r'|\([^()]+\))((?:[_^](?:\{[^{}]+\}|[+-]?\w+)|['+SUB+SUP+r']+)+)')
EXPLICIT=re.compile(r'\$\$?([^$]+)\$\$?|\\\((.+?)\\\)|\\\[(.+?)\\\]',re.S)
CHUNK=re.compile(r'[A-Za-zΑ-ω0-9][A-Za-zΑ-ω0-9\s.,=+*/^_{}()\[\]<>≤≥±×⋅−\-'+re.escape(SUB+SUP)+r']*')


@lru_cache(maxsize=256)
def latex_math(latex):
    from .markdown import invoke
    from .engine import NS
    data=invoke(['--from=markdown+tex_math_dollars','--to=docx','-o','-'],input=('$'+latex+'$').encode())
    with ZipFile(io.BytesIO(data)) as z:tree=E.fromstring(z.read('word/document.xml'))
    found=tree.xpath('.//m:oMath',namespaces=NS)
    if len(found)!=1:raise ValueError('Не удалось преобразовать LaTeX в уравнение Word.')
    return E.tostring(found[0])


def plain_math(value,rules,size):
    from .engine import el,mathrun,indexed,SUBS,SUPS
    out=el('m:oMath');offset=0
    # Known plain aliases become explicit indices before recognizing generic scripts.
    for alias,(base,index) in rules['inline_indices'].items():
        value=re.sub(r'(?<!\w)'+re.escape(alias)+r'(?!\w)',lambda _:base+'_{'+index+'}',value)
    for match in SCRIPT.finditer(value):
        if match.start()>offset:out.append(mathrun(value[offset:match.start()],size))
        base,suffix=match.groups();node=mathrun(base,size)
        for token in re.finditer(r'([_^])(?:\{([^{}]+)\}|([+-]?\w+))|(['+SUB+r']+)|(['+SUP+r']+)',suffix):
            sub=token[1]=='_' or token[4] is not None
            script=(token[2] or token[3] or token[4] or token[5]).translate(SUBS if sub else SUPS)
            wrapped=el('m:sSub' if sub else 'm:sSup');b=el('m:e');s=el('m:sub' if sub else 'm:sup')
            b.append(node);s.append(mathrun(script,size));wrapped.extend([b,s]);node=wrapped
        out.append(node);offset=match.end()
    if offset<len(value):out.append(mathrun(value[offset:],size))
    return out


def normalize(p,rules,size,issues,location):
    from .engine import W,M,NS,text,code_run,run,Issue,PROTECTED,CITE
    # Word often stores a leading layout tab and the formula text in the same run.
    # Separate them without dropping tabs, field controls, footnotes or run formatting.
    for r in list(p):
        if r.tag!=W+'r' or code_run(r) or r.find('w:t',NS) is None:continue
        content=[n for n in r if n.tag!=W+'rPr']
        if all(n.tag==W+'t' for n in content):continue
        index=p.index(r);rp=r.find('w:rPr',NS)
        for i,child in enumerate(content):
            split=E.Element(W+'r',attrib=dict(r.attrib))
            if rp is not None:split.append(copy.deepcopy(rp))
            split.append(copy.deepcopy(child));p.insert(index+i,split)
        p.remove(r)
    group=[]
    def flush():
        if not group:return
        pieces=[];value=''
        for r in group:
            content=text(r);mark=r.find('w:rPr/w:vertAlign',NS)
            if mark is not None and mark.get(W+'val') in ('superscript','subscript'):
                content=('^' if mark.get(W+'val')=='superscript' else '_')+'{'+content+'}'
            pieces.append((len(value),len(value)+len(content),content,r.find('w:rPr',NS)));value+=content
        protected=[]
        for pat in (PROTECTED,CITE):
            for m in pat.finditer(value):
                # a/b can be a mathematical ratio; full URLs, files and code stay protected.
                if pat is PROTECTED and '/' in m[0] and not any(c in m[0] for c in '.:\\'):continue
                protected.append(m.span())
        # A final (n) is an equation label, not part of its mathematical value.
        label=re.search(r'\s+\(\d+\)\s*$',value)
        if label:protected.append(label.span())
        searchable=list(value)
        for a,b in protected:searchable[a:b]=['Ж']*(b-a)
        searchable=''.join(searchable)
        spans=[]
        from .unicode_math import complete_formula
        complete=complete_formula(value,pieces)
        if complete:spans.append((*complete,True))
        for m in EXPLICIT.finditer(value):spans.append((m.start(),m.end(),next(x for x in m.groups() if x is not None),True))
        for pattern in (CHUNK,SCRIPT):
            for m in pattern.finditer(searchable):
                raw=m[0];trim=raw.strip().rstrip('.,');start=m.start()+len(raw)-len(raw.lstrip());end=start+len(trim)
                if not trim or any(start<b and end>a for a,b in protected) or any(start<b and end>a for a,b,_,_ in spans):continue
                if pattern is CHUNK:
                    # Trim a label/citation before testing this expression.
                    limit=min([a for a,b in protected if start<=a<end] or [end]);trim=value[start:limit].strip().rstrip('.,');end=start+len(trim)
                    if not re.search(r'[=<>≤≥+*/×⋅]|[_^]|['+SUB+SUP+']',trim) or re.search(r'[=<>+*/_^−-]$',trim):continue
                    words=re.findall(r'[A-Za-z]{2,}',trim)
                    if any(w not in ('sin','cos','tan','log','ln','exp','sqrt','min','max','Rb','F1') and w not in rules['inline_indices'] and (len(w)>3 or w.lower() in ('the','and','for','or','in','on','is','of','to','as','are')) for w in words):continue
                if start<end:spans.append((start,end,trim,False))
        spans.sort();selected=[]
        for entry in spans:
            if not selected or entry[0]>=selected[-1][1]:selected.append(entry)
        if not selected:
            if any(r.find('w:rPr/w:vertAlign',NS) is not None for r in group):issues.append(Issue('manual','script_ambiguous','Не удалось однозначно определить основание индекса / степени.',location))
            group.clear();return
        replacements=[];offset=0
        def append_text(a,b):
            for x,y,content,rp in pieces:
                if x<b and y>a:replacements.append(run(content[max(a,x)-x:min(b,y)-x],rp))
        try:
            for a,b,raw,latex in selected:
                append_text(offset,a)
                replacements.append(E.fromstring(latex_math(raw)) if latex else plain_math(raw,rules,size));offset=b
            append_text(offset,len(value))
        except (ValueError,RuntimeError,OSError) as error:
            issues.append(Issue('manual','math_conversion','Проверьте формулу: '+str(error),location));group.clear();return
        parent=group[0].getparent();index=parent.index(group[0])
        if complete:
            for node in replacements:
                for t in node.xpath('.//w:t',namespaces=NS):
                    t.text=re.sub(r'\\(?=\(\d+\)\s*$)','',t.text or '')
        for r in group:parent.remove(r)
        for i,node in enumerate(replacements):parent.insert(index+i,node)
        issues.append(Issue('fix','native_math','Перевести текстовую формулу, степень или индекс в уравнение Word.',location));group.clear()
    for r in list(p):
        if r.tag==W+'r' and not code_run(r) and all(c.tag in (W+'rPr',W+'t') for c in r):group.append(r)
        else:flush()
    flush()
    # Unicode / linear scripts already inside a math run also need structured objects.
    for r in list(p.xpath('.//m:r',namespaces=NS)):
        value=''.join(r.xpath('./m:t/text()',namespaces=NS))
        if not SCRIPT.search(value):continue
        parent=r.getparent();index=parent.index(r);nodes=list(plain_math(value,rules,size));parent.remove(r)
        for i,node in enumerate(nodes):parent.insert(index+i,node)
