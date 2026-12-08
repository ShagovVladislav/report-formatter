"""Local OOXML edits. Unchanged ZIP parts (including all images) stay byte-identical."""
from __future__ import annotations

import copy
import hashlib
import html
import json
import os
import re
import tempfile
from dataclasses import asdict, dataclass
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from zipfile import ZipFile
from .references import normalize_web
from .unicode_math import SUBS as UNICODE_SUBS, SUPS as UNICODE_SUPS

from lxml import etree as E

ROOT = Path(__file__).resolve().parents[1]
NS = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
      "m": "http://schemas.openxmlformats.org/officeDocument/2006/math"}
W, M = "{" + NS["w"] + "}", "{" + NS["m"] + "}"
SPACE = "{http://www.w3.org/XML/1998/namespace}space"
DECIMAL = re.compile(r"(?<![\w.,])\d+[.,]\d+(?!\d)(?![.,]\d)")
PROTECTED = re.compile(r"https?://\S+|\b\d+(?:\.\d+){2,}\b|\b\d{1,4}[./]\d{1,2}[./]\d{1,4}\b|\b[\w-]+\.[A-Za-zА-Яа-я][\w.]*|[A-Za-z]:[\\/]\S+|[\w.-]+[\\/][\w.\\/-]+")
CITE = re.compile(r"\[(\d+(?:\s*[-–—,;]\s*\d+)*)\]")
SUBS = str.maketrans(UNICODE_SUBS)
SUPS = str.maketrans(UNICODE_SUPS)
SUB_CHARS=re.escape(''.join(UNICODE_SUBS))
SUP_CHARS=re.escape(''.join(c for c in UNICODE_SUPS if c not in UNICODE_SUBS))
UNICODE_INDEX = r"[A-Za-zΑ-ωА-Яа-яЁё]["+SUB_CHARS+r"]+["+SUP_CHARS+r"]*"


def q(name):
    prefix, local = name.split(":")
    return "{" + NS[prefix] + "}" + local


def el(name, **attrs):
    out = E.Element(q(name))
    for k, v in attrs.items():
        out.set(q(k.replace("_", ":")), str(v))
    return out


def prop(parent, name, **attrs):
    item = parent.find(q(name))
    if item is None:
        item = el(name)
        if name == 'w:rPr' and parent.tag == W+'r': parent.insert(0,item)
        else: parent.append(item)
    for k, v in attrs.items():
        item.set(q(k.replace("_", ":")), str(v))
    return item


def remove(parent, name):
    for item in parent.findall(q(name)):
        parent.remove(item)


def ppr(p):
    item = p.find(W + "pPr")
    if item is None:
        item = el("w:pPr")
        p.insert(0, item)
    return item


def text(p):
    return "".join(p.xpath(".//w:t/text()", namespaces=NS))


def alltext(p):
    return "".join(p.xpath(".//w:t/text()|.//m:t/text()", namespaces=NS))


def heading_key(value):
    return re.sub(r'^\s*\d+(?:\.\d+)*(?:[.)])?\s+','',value).strip().upper()


def unlink(p,pkg=None):
    targets={}
    if pkg is not None:
        rels=E.fromstring(pkg.parts['word/_rels/document.xml.rels'])
        targets={r.get('Id'):r.get('Target','') for r in rels if r.get('Type','').endswith('/hyperlink')}
    for link in list(p.xpath('.//w:hyperlink|.//w:fldSimple[contains(@w:instr,"HYPERLINK")]',namespaces=NS)):
        parent=link.getparent();index=parent.index(link)
        target=targets.get(link.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'),'')
        instruction=link.get(W+'instr','')
        match=re.search(r'HYPERLINK\s+"([^"\r\n]+)"',instruction,re.I)
        if match:target=match[1]
        for child in list(link):parent.insert(index,child);index+=1
        if target.startswith(('http://','https://')) and target not in text(p):parent.insert(index,run(' '+target))
        parent.remove(link)
    # Complex HYPERLINK fields: retain their visible result and remove field code/control runs.
    start=None
    for i,r in enumerate(list(p)):
        if r.xpath('./w:fldChar[@w:fldCharType="begin"]',namespaces=NS):start=i
        if start is not None and r.xpath('./w:fldChar[@w:fldCharType="end"]',namespaces=NS):
            block=list(p)[start:i+1]
            instruction=''.join(''.join(n.xpath('.//w:instrText/text()',namespaces=NS)) for n in block)
            if 'HYPERLINK' in instruction.upper():
                target=re.search(r'HYPERLINK\s+"([^"\r\n]+)"',instruction,re.I)
                if target and target[1].startswith(('http://','https://')) and target[1] not in text(p):p.append(run(' '+target[1]))
                for n in block:
                    for child in list(n):
                        if child.tag in (W+'fldChar',W+'instrText'):n.remove(child)
            start=None
    for r in p.xpath('.//w:r',namespaces=NS):
        rp=prop(r,'w:rPr')
        style=rp.find('w:rStyle',NS)
        if style is not None and 'hyperlink' in style.get(W+'val','').lower():rp.remove(style)
        prop(rp,'w:u',w_val='none')


def code_run(r):
    style=r.find('w:rPr/w:rStyle',NS)
    if style is not None and any(x in style.get(W+'val','').lower() for x in ('code','verbatim','код')):return True
    fonts=r.find('w:rPr/w:rFonts',NS)
    return fonts is not None and fonts.get(W+'ascii') in ('Consolas','Courier New')


def font(rp, family, pt):
    f = prop(rp, "w:rFonts")
    for k in list(f.attrib):
        if E.QName(k).localname.lower().endswith("theme"):
            del f.attrib[k]
    for key in ("ascii", "hAnsi", "eastAsia", "cs"):
        f.set(W + key, family)
    prop(rp, "w:sz", w_val=round(pt * 2))
    prop(rp, "w:szCs", w_val=round(pt * 2))
    prop(rp, "w:color", w_val="000000")


def run(value, rp=None):
    r = el("w:r")
    if rp is not None:
        r.append(copy.deepcopy(rp))
    t = el("w:t")
    t.text = value
    if value.startswith(" ") or value.endswith(" "):
        t.set(SPACE, "preserve")
    r.append(t)
    return r


def mathrun(value, pt):
    r = el("m:r")
    font(prop(r, "w:rPr"), "Cambria Math", pt)
    t = el("m:t")
    t.text = value
    t.set(SPACE, "preserve")
    r.append(t)
    return r


def indexed(base, index, pt, power=""):
    s = el("m:sSub")
    b, i = el("m:e"), el("m:sub")
    b.append(mathrun(base, pt)); i.append(mathrun(index, pt))
    s.extend([b, i])
    if power:
        out, b, power_node = el("m:sSup"), el("m:e"), el("m:sup")
        b.append(s); power_node.append(mathrun(power, pt)); out.extend([b, power_node])
        return out
    return s


def round_text(value, places=3, tiny="preserve"):
    protected = [m.span() for m in PROTECTED.finditer(value)]
    quantum = Decimal(1).scaleb(-places)
    skipped = []

    def replace(m):
        if any(a <= m.start() < b for a, b in protected):
            return m[0]
        literal = m[0].replace(",", ".")
        # Preserve the precision supplied by the author; only shorten longer decimals.
        if len(literal.split(".", 1)[1]) <= places:
            return literal.replace(".", ",")
        number = Decimal(literal)
        rounded = number.quantize(quantum, rounding=ROUND_HALF_UP)
        if rounded == 0 and number != 0 and tiny == "preserve":
            skipped.append(m[0])
            return m[0]
        return format(rounded, f".{places}f").replace(".", ",")
    return DECIMAL.sub(replace, value), skipped


def replace_spans(p, edits):
    """Change text across fragmented Word runs, keeping their existing properties."""
    nodes = p.xpath(".//w:t", namespaces=NS)
    starts, offset = [], 0
    for n in nodes:
        starts.append(offset); offset += len(n.text or "")
    for start, end, value in sorted(edits, reverse=True):
        hit = [i for i, n in enumerate(nodes) if starts[i] < end and starts[i] + len(n.text or "") > start]
        if not hit:
            continue
        first, last = hit[0], hit[-1]
        a = start - starts[first]; b = end - starts[last]
        left = (nodes[first].text or "")[:a]
        right = (nodes[last].text or "")[b:]
        nodes[first].text = left + value + (right if first == last else "")
        if first != last:
            for i in hit[1:-1]: nodes[i].text = ""
            nodes[last].text = right
    for n in nodes:
        if (n.text or "").startswith(" ") or (n.text or "").endswith(" "):
            n.set(SPACE, "preserve")


def strip_prefix(p, pattern=r"^\s*\d+(?:\.\d+)*(?:[.)])?\s*"):
    m = re.match(pattern, text(p))
    if m:
        replace_spans(p, [(0, m.end(), "")])
    done = False
    for r in p.xpath(".//w:r", namespaces=NS):
        for flow in list(r):
            if flow.tag == W + "t" and (flow.text or "").strip(): done = True; break
            if flow.tag == W + "tab": r.remove(flow)
        if done: break
    for r in list(p.xpath('.//w:r', namespaces=NS)):
        if not text(r) and all(c.tag in (W+'rPr', W+'t') for c in r):
            r.getparent().remove(r)


def round_paragraph(p, rules, issues, location):
    # A number can span several formatted runs. Native math, code, fields and links break groups.
    group = []

    def flush():
        if not group: return
        wrapper = el('w:p')
        for r in group: wrapper.append(copy.deepcopy(r))
        raw = text(wrapper); protected = [m.span() for m in PROTECTED.finditer(raw)]; edits = []
        for m in DECIMAL.finditer(raw):
            if any(a <= m.start() < b for a,b in protected): continue
            value, skipped = round_text(m[0], rules['decimal_places'], rules['tiny_values'])
            if value != m[0]: edits.append((*m.span(), value))
            for tiny in skipped: issues.append(Issue('warning','tiny_decimal',f'{tiny} оставлено: округление обнулит значение.',location))
        replace_spans(wrapper, edits)
        originals = [t for r in group for t in r.xpath('.//w:t', namespaces=NS)]
        for old,new in zip(originals, wrapper.xpath('.//w:t',namespaces=NS)):
            old.text = new.text
            if new.get(SPACE): old.set(SPACE,new.get(SPACE))
        group.clear()

    for r in p:
        code = r.tag == W+'r' and code_run(r)
        if r.tag == W+'r' and not code and not r.xpath('.//w:fldChar|.//w:instrText|./w:tab|./w:br|.//w:drawing',namespaces=NS): group.append(r)
        else: flush()
    flush()


def is_blank(p):
    return (p is not None and p.tag == W + "p" and not alltext(p).strip()
            and not p.xpath(".//w:drawing|.//w:fldChar|.//w:br|.//w:bookmarkStart|.//w:sectPr", namespaces=NS))


def display_math(p):
    # A standalone unit or symbol in a table cell is inline content, not a numbered equation.
    if any(a.tag==W+'tc' for a in p.iterancestors()):return False
    return bool(p.xpath("./m:oMathPara", namespaces=NS)) or (bool(p.xpath("./m:oMath", namespaces=NS))
            and re.fullmatch(r"\s*(?:\(\d+\))?\s*", text(p)) is not None)


@dataclass
class Issue:
    kind: str
    code: str
    message: str
    location: str = ""


def default_rules_path():
    local=ROOT/'rules.local.json'
    return local if local.is_file() else ROOT/'rules.json'


def load_rules(path=None):
    with open(path or default_rules_path(), encoding="utf-8-sig") as f:
        rules = json.load(f)
    if not 0 <= int(rules["decimal_places"]) <= 12:
        raise ValueError("decimal_places должен быть в диапазоне 0–12")
    for key in ("body_pt", "body_line", "table_pt", "equation_pt"):
        if not 0 < float(rules[key]) < 100:
            raise ValueError(f"Недопустимое значение {key}")
    if set(rules["margins_cm"]) != {"top", "bottom", "left", "right"}:
        raise ValueError("Укажите четыре поля страницы")
    return rules


class Package:
    def __init__(self, path):
        self.path = Path(path).resolve()
        with ZipFile(self.path) as z:
            self.infos = z.infolist()
            self.parts = {n.filename: z.read(n.filename) for n in self.infos}
        parser = E.XMLParser(resolve_entities=False, no_network=True)
        self.document = E.fromstring(self.parts["word/document.xml"], parser)
        self.styles = E.fromstring(self.parts["word/styles.xml"], parser)
        self.numbering=E.fromstring(self.parts['word/numbering.xml'],parser) if 'word/numbering.xml' in self.parts else None
        self.body = self.document.find("w:body", NS)
        self.style_map = {s.get(W + "styleId"): s for s in self.styles.findall("w:style", NS)}

    def style_name(self, p):
        s = p.find("w:pPr/w:pStyle", NS)
        sid = s.get(W + "val") if s is not None else ""
        style = self.style_map.get(sid)
        name = style.find("w:name", NS) if style is not None else None
        return (name.get(W + "val") if name is not None else sid).lower()

    def level(self, p):
        sid_node = p.find("w:pPr/w:pStyle", NS)
        sid = sid_node.get(W + "val") if sid_node is not None else ""
        direct = p.find("w:pPr/w:outlineLvl", NS)
        if direct is not None and int(direct.get(W + "val", "9")) < 9:
            return int(direct.get(W + "val")) + 1
        seen = set()
        while sid in self.style_map and sid not in seen:
            seen.add(sid); s = self.style_map[sid]
            name = s.find("w:name", NS)
            name = name.get(W + "val", "").lower() if name is not None else ""
            m = re.fullmatch(r"(?:heading|заголовок)\s*(\d)", name)
            if m: return int(m[1])
            out = s.find("w:pPr/w:outlineLvl", NS)
            if out is not None and int(out.get(W + "val", "9")) < 9: return int(out.get(W + "val")) + 1
            base = s.find("w:basedOn", NS)
            sid = base.get(W + "val", "") if base is not None else ""
        return None

    def save(self, output, overwrite=False):
        output = Path(output).resolve()
        if output == self.path:
            raise ValueError("Исходный файл перезаписывать нельзя. Укажите другой путь.")
        if output.exists() and not overwrite:
            raise FileExistsError(f"Файл уже существует: {output}")
        output.parent.mkdir(parents=True, exist_ok=True)
        data = dict(self.parts)
        if self.numbering is not None:
            data['word/numbering.xml']=E.tostring(self.numbering,encoding='UTF-8',xml_declaration=True,standalone=True)
            relns='{http://schemas.openxmlformats.org/package/2006/relationships}'
            rels=E.fromstring(data['word/_rels/document.xml.rels'])
            if not any(x.get('Type','').endswith('/numbering') for x in rels):
                ids={x.get('Id') for x in rels};index=1
                while 'rId'+str(index) in ids:index+=1
                E.SubElement(rels,relns+'Relationship',Id='rId'+str(index),Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering',Target='numbering.xml')
                data['word/_rels/document.xml.rels']=E.tostring(rels,encoding='UTF-8',xml_declaration=True,standalone=True)
            types=E.fromstring(data['[Content_Types].xml'])
            if not any(x.get('PartName')=='/word/numbering.xml' for x in types):
                E.SubElement(types,'{http://schemas.openxmlformats.org/package/2006/content-types}Override',PartName='/word/numbering.xml',ContentType='application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml')
                data['[Content_Types].xml']=E.tostring(types,encoding='UTF-8',xml_declaration=True,standalone=True)
        for name, root in [("word/document.xml", self.document), ("word/styles.xml", self.styles)]:
            data[name] = E.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)
        if "word/settings.xml" in data:
            settings = E.fromstring(data["word/settings.xml"])
            prop(settings, "w:updateFields", w_val="true")
            data["word/settings.xml"] = E.tostring(settings, encoding="UTF-8", xml_declaration=True, standalone=True)
        fd, tmp = tempfile.mkstemp(suffix=".docx", dir=output.parent)
        os.close(fd)
        try:
            with ZipFile(tmp, "w") as z:
                for info in self.infos: z.writestr(copy.deepcopy(info), data[info.filename])
                for name in set(data)-{i.filename for i in self.infos}:z.writestr(name,data[name])
            with ZipFile(tmp) as z:
                if z.testzip() is not None: raise ValueError("Ошибка проверки ZIP")
                for name, original in self.parts.items():
                    if name.startswith("word/media/") and z.read(name) != original:
                        raise ValueError("Изменились исходные изображения")
            os.replace(tmp, output)
        finally:
            if os.path.exists(tmp): os.unlink(tmp)
        return output


def numbers_in_citation(s):
    result = []
    for item in re.split(r"[,;]", s):
        ends = re.split(r"\s*[-–—]\s*", item.strip())
        if len(ends) == 1: result.append(int(ends[0]))
        elif len(ends) == 2:
            a, b = map(int, ends)
            if a > b or b - a > 1000: raise ValueError("Некорректный диапазон ссылок")
            result.extend(range(a, b + 1))
    return result


def convert_indices(p, rules, size, issues, location):
    aliases = rules["inline_indices"]
    names = "|".join(re.escape(s) for s in sorted(aliases, key=len, reverse=True))
    pattern = re.compile(r"(?<![\w])(?:" + names + "|" + UNICODE_INDEX + r")(?![\w])")

    def make(token):
        if token in aliases: return indexed(*aliases[token], size)
        m = re.fullmatch(r"(.)(["+SUB_CHARS+r"]+)(["+SUP_CHARS+r"]*)", token)
        return indexed(m[1], m[2].translate(SUBS), size, m[3].translate(SUPS))

    # Existing math: replace token runs inside fractions, roots etc., keeping their enclosing structure.
    for r in list(p.xpath(".//m:r", namespaces=NS)):
        value = "".join(r.xpath("./m:t/text()", namespaces=NS)); found = list(pattern.finditer(value))
        if not found: continue
        parent, index, off = r.getparent(), r.getparent().index(r), 0
        items = []
        for m in found:
            if m.start() > off: items.append(mathrun(value[off:m.start()], size))
            items.append(make(m[0])); off = m.end()
        if off < len(value): items.append(mathrun(value[off:], size))
        parent.remove(r)
        for j, n in enumerate(items): parent.insert(index + j, n)
    for r in list(p.findall("w:r", NS)):
        if code_run(r):continue
        if r.xpath(".//w:drawing|.//w:fldChar|.//w:instrText|./w:tab|./w:br", namespaces=NS): continue
        value = text(r); found = list(pattern.finditer(value))
        if not found: continue
        rp = r.find("w:rPr", NS); index, off, items = p.index(r), 0, []
        for m in found:
            if m.start() > off: items.append(run(value[off:m.start()], rp))
            math = el("m:oMath"); math.append(make(m[0])); items.append(math); off = m.end()
        if off < len(value): items.append(run(value[off:], rp))
        p.remove(r)
        for j, n in enumerate(items): p.insert(index + j, n)
    # Word's font-based subscripts are also converted when the base is unambiguous.
    for r in list(p.findall("w:r", NS)):
        mark = r.find("w:rPr/w:vertAlign", NS)
        if mark is None or mark.get(W + "val") != "subscript": continue
        previous = r.getprevious(); value = text(r)
        if previous is not None and previous.tag == W + "r" and re.fullmatch(r"[A-Za-zΑ-ω0-9]+", value):
            leaves = previous.findall("w:t", NS)
            if leaves and re.search(r"[A-Za-zΑ-ω]$", leaves[-1].text or ""):
                base = leaves[-1].text[-1]; leaves[-1].text = leaves[-1].text[:-1]
                math = el("m:oMath"); math.append(indexed(base, value, size)); p.replace(r, math); continue
        issues.append(Issue("warning", "subscript_ambiguous", "Нижний индекс не удалось связать с основанием; проверьте вручную.", location))
    if pattern.search(''.join(text(r) for r in p.findall('w:r',NS) if not code_run(r))):
        issues.append(Issue("warning", "index_split", "Обозначение с индексом разбито между сложными элементами Word; проверьте вручную.", location))


def bibliography(pkg, rules, issues, toc):
    body = pkg.body; children = list(body)
    start = next((i for i, p in enumerate(children) if heading_key(text(p)) in rules["bibliography_headings"]), None)
    if start is None:
        issues.append(Issue("manual", "bibliography_missing", "Библиографический список не найден; если источников нет, это допустимо."))
        return set()
    records = []
    for p in children[start + 1:]:
        if p.tag == W + "sectPr": break
        if p.tag in (W+'bookmarkStart',W+'bookmarkEnd',W+'proofErr'):continue
        if p.tag != W + "p" or pkg.level(p):
            issues.append(Issue("warning", "bibliography_structure", "Сложная структура библиографии: автоматическая перенумерация пропущена.")); return set()
        if text(p).strip(): records.append(p)
    ids, explicit = {}, {}
    for ordinal, p in enumerate(records, 1):
        leaves = p.xpath(".//w:t", namespaces=NS)
        first = (leaves[0].text or "").strip() if leaves else ""
        m = re.match(r"^\s*(\d+)[.)]\s+", text(p))
        separate = bool(re.fullmatch(r"\d+[.]?", first) and p.xpath(".//w:r/w:tab", namespaces=NS))
        num = int(re.match(r"\d+", first)[0]) if separate else int(m[1]) if m else ordinal
        if num in ids:
            issues.append(Issue("error", "duplicate_source", f"Повтор номера источника {num}; список не изменён.")); return set(records)
        ids[num] = p; explicit[num] = bool(separate or m)
    order, citations = [], []
    for outer in children[:start]:
        for p in outer.xpath("self::w:p|.//w:p", namespaces=NS):
            if p in toc: continue
            if any(x in pkg.style_name(p) for x in ('code','код')):continue
            excluded=[];offset=0
            for t in p.xpath('.//w:t',namespaces=NS):
                value=t.text or ''
                if code_run(t.getparent()):excluded.append((offset,offset+len(value)))
                offset+=len(value)
            for m in CITE.finditer(text(p)):
                if any(a<=m.start()<b for a,b in excluded):continue
                nums = numbers_in_citation(m[1]); citations.append((p, m.span(), nums))
                for n in nums:
                    if n not in order: order.append(n)
    missing = set(order) - set(ids)
    if missing:
        issues.append(Issue("error", "missing_source", f"Нет источников для ссылок: {sorted(missing)}; ссылки не изменены.")); return set(records)
    assignment = {n for n, p in ids.items() if re.search(r"задани[ея]\s+(?:к|по)\s+лабораторн|методическ.*задание", text(p), re.I)} if rules["remove_assignment_source"] else set()
    kept = [n for n in order if n not in assignment]
    if not rules["remove_uncited_sources"]:
        kept += [n for n in ids if n not in kept and n not in assignment]
    mapping = {old: new for new, old in enumerate(kept, 1)}
    edits = {}
    for p, span, nums in citations:
        new = list(dict.fromkeys(mapping[n] for n in nums if n in mapping))
        value = "[" + ", ".join(map(str, new)) + "]" if new else ""
        edits.setdefault(p, []).append((*span, value))
    for p, values in edits.items(): replace_spans(p, values)
    before = E.tostring(body)
    for p in records: body.remove(p)
    for new, old in enumerate(kept, 1):
        p = ids[old]
        if not rules.get('bibliography_hyperlinks',False):unlink(p,pkg)
        if explicit[old]: strip_prefix(p, r"^\s*\d+[.]?[)]?\s*")
        original=text(p).strip()
        normalized,inferred=normalize_web(original,rules.get('bibliography_accessed'),rules.get('web_sources'))
        if normalized!=original:
            replace_spans(p,[(0,len(text(p)),normalized)])
            for empty_run in list(p.xpath('.//w:r',namespaces=NS)):
                if not text(empty_run) and all(c.tag in (W+'rPr',W+'t') for c in empty_run):empty_run.getparent().remove(empty_run)
            issues.append(Issue('fix','bibliography_web','Оформить электронный источник: страница, электронный ресурс, сайт, URL и дата обращения.'))
            if inferred:issues.append(Issue('manual','reference_metadata','Название сайта определено по адресу. Проверьте запись: '+normalized))
        pp = ppr(p)
        for name in ("w:pStyle", "w:numPr"): remove(pp, name)
        cfg={'left_cm':1.25,'right_cm':0,'hanging_cm':1.25,'before_pt':0,'after_pt':0,'line':1.5}
        cfg.update(rules.get('bibliography_paragraph',{}))
        ind=prop(pp,'w:ind');ind.attrib.clear()
        for key,value in [('left',cfg['left_cm']),('right',cfg['right_cm']),('hanging',cfg['hanging_cm'])]:
            ind.set(W+key,str(round(value*1440/2.54)))
        prop(pp,'w:outlineLvl',w_val=9)
        prop(pp,'w:mirrorIndents',w_val=0)
        prop(pp,'w:contextualSpacing',w_val=0)
        tabs = prop(pp, "w:tabs")
        tab_pos=str(round(cfg['left_cm']*1440/2.54))
        if [(t.get(W+'val'),t.get(W+'pos')) for t in tabs] != [('left',tab_pos)]:
            for t in list(tabs): tabs.remove(t)
            tabs.append(el("w:tab", w_val="left", w_pos=tab_pos))
        spacing=prop(pp,'w:spacing');spacing.attrib.clear()
        prop(pp, "w:spacing", w_before=round(cfg['before_pt']*20), w_after=round(cfg['after_pt']*20), w_line=round(cfg['line']*240), w_lineRule="auto")
        prop(pp, "w:jc", w_val="both")
        prefix = run(str(new)); font(prop(prefix, 'w:rPr'),rules['font'],rules['body_pt'])
        tabrun = el('w:r'); font(prop(tabrun,'w:rPr'),rules['font'],rules['body_pt']);tabrun.append(el('w:tab'))
        p.insert(1, prefix); p.insert(2, tabrun)
        body.insert(start + new, p)
    if before != E.tostring(body): issues.append(Issue("fix", "bibliography_order", "Упорядочить источники и ссылки; убрать задание и неиспользованные записи."))
    return {ids[n] for n in kept}


def transform(pkg, rules):
    issues = []
    if pkg.document.xpath(".//w:ins|.//w:del", namespaces=NS):
        return [Issue("error", "tracked_changes", "Сначала примите или отклоните исправления Word. Автоматические правки не выполнены.")]
    if rules.get('replace_em_dash',True):
        changed=False
        for node in pkg.document.xpath('.//w:t|.//m:t',namespaces=NS):
            if '—' in (node.text or ''):node.text=node.text.replace('—','-');changed=True
        for name,data in list(pkg.parts.items()):
            if re.fullmatch(r'word/(?:header\d+|footer\d+|footnotes|endnotes)\.xml',name):
                tree=E.fromstring(data)
                for node in tree.xpath('.//w:t|.//m:t',namespaces=NS):
                    if '—' in (node.text or ''):node.text=node.text.replace('—','-');changed=True
                pkg.parts[name]=E.tostring(tree,encoding='UTF-8',xml_declaration=True,standalone=True)
        if changed:issues.append(Issue('fix','em_dash','Заменить длинное тире на дефис.'))
    # Style lookup works with Russian/English names and derived heading styles.
    toc = {p for p in pkg.document.findall(".//w:p", NS) if re.search(r"^(toc|содержание)\s*\d", pkg.style_name(p))
           or p.xpath(".//w:instrText[contains(., 'PAGEREF')]", namespaces=NS)}
    children = list(pkg.body)
    anchors = [i for i, p in enumerate(children) if p.tag == W + "p" and
               (pkg.level(p) or text(p).strip().upper() in rules["structural_headings"] or text(p).strip().upper() == "СОДЕРЖАНИЕ")]
    cover_end = min(anchors) if anchors and rules["preserve_cover"] else 0
    if not anchors:
        issues.append(Issue("warning", "headings_unknown", "Нет распознанных заголовков. Отметьте их стилями «Заголовок 1/2»; титул автоматически не распознан."))
        if rules["preserve_cover"]: cover_end = len(children)
    cover = set(children[:cover_end])
    # Disable heading style list IDs so removing typed prefixes does not leave automatic numbers.
    old_styles = E.tostring(pkg.styles)
    numbering_id=None
    if rules['heading_numbers']:
        from .numbering import configure
        numbering_id=configure(pkg,rules,issues)
    else:
        for s in pkg.style_map.values():
            name = s.find("w:name", NS)
            if name is not None and re.fullmatch(r"(?:heading|заголовок)\s*\d", name.get(W + "val", "").lower()):
                pp = prop(s, "w:pPr"); remove(pp, "w:numPr")
    if old_styles != E.tostring(pkg.styles): issues.append(Issue("fix", "heading_styles", "Настроить нумерацию в стилях заголовков."))
    bib = bibliography(pkg, rules, issues, toc)
    # Page size and margins, retaining landscape orientation where present.
    for idx, section in enumerate(pkg.document.findall(".//w:sectPr", NS), 1):
        old = E.tostring(section); landscape = section.find("w:pgSz", NS)
        landscape = landscape is not None and landscape.get(W + "orient") == "landscape"
        prop(section, "w:pgSz", w_w=16838 if landscape else 11906, w_h=11906 if landscape else 16838)
        margins = prop(section, "w:pgMar")
        for key, value in rules["margins_cm"].items(): margins.set(W + key, str(round(value * 1440 / 2.54)))
        if old != E.tostring(section): issues.append(Issue("fix", "page_geometry", "Установить формат A4 и поля из правил.", f"Раздел {idx}"))
    equation_number = 0
    for idx, p in enumerate(list(pkg.document.findall(".//w:p", NS)), 1):
        if p in cover: continue
        before = E.tostring(p); location = f"Абзац {idx}: {alltext(p)[:75]}"
        value = text(p).strip(); name = pkg.style_name(p); level = pkg.level(p)
        table = any(a.tag == W + "tbl" for a in p.iterancestors())
        if table and level in (1,2) and numbering_id:prop(prop(ppr(p),'w:numPr'),'w:numId',w_val=0)
        if table:level=None
        row=next((a for a in p.iterancestors() if a.tag==W+'tr'),None)
        header_row=row is not None and row.getparent().find('w:tr',NS) is row
        picture = bool(p.xpath(".//w:drawing", namespaces=NS))
        structural = not table and heading_key(value) in rules["structural_headings"]
        caption = bool(re.match(r"^(Рисунок|Таблица)\s+\d+", value)) or name in ("caption", "image caption", "table caption", "подпись рисунка", "подпись таблицы")
        code = ("code" in name or "код" in name or value.startswith((".venv", "python ", "py -")))
        if not code and p not in bib and p not in toc and not level and not structural and not picture:
            from .mathify import normalize
            normalize(p,rules,rules['table_pt'] if table else rules['body_pt'],issues,location)
        formula = display_math(p)
        value=text(p).strip()
        if not formula and not code and len(value)<220 and re.search(r'[=<>].*\(\d+\)\s*$',value):
            issues.append(Issue('warning','plain_formula','Похоже на формулу, набранную обычным текстом. Переведите её в формулу Word или LaTeX в Markdown.',location))
        if p in toc:
            if not rules["heading_numbers"]: strip_prefix(p)
            else:
                # The number's suffix tab must not become a TOC dot leader before the title.
                tabs=p.xpath('.//w:r/w:tab',namespaces=NS)
                if len(tabs)>1:
                    prefix=''
                    for child in p.iter():
                        if child is tabs[0]:break
                        if child.tag==W+'t':prefix+=child.text or ''
                    if re.fullmatch(r'\d+(?:\.\d+)*',prefix.strip()):
                        space=el('w:t');space.text=' ';space.set(SPACE,'preserve');tabs[0].getparent().replace(tabs[0],space)
            # Keep field codes, hyperlinks, page caches and TOC indentation intact.
        elif level or structural or value.upper() == "СОДЕРЖАНИЕ":
            if level or structural: strip_prefix(p)
            pp = ppr(p)
            if numbering_id and level in (1,2) and not structural and value.upper()!='СОДЕРЖАНИЕ':
                np=prop(pp,'w:numPr');prop(np,'w:ilvl',w_val=level-1);prop(np,'w:numId',w_val=numbering_id)
            elif numbering_id:prop(prop(pp,'w:numPr'),'w:numId',w_val=0)
            else:remove(pp,'w:numPr')
            prop(pp, "w:jc", w_val="center" if level == 1 or structural or value.upper() == "СОДЕРЖАНИЕ" else "left")
            prop(pp, "w:ind", w_left=0, w_right=0, w_firstLine=0 if level == 1 or structural else 709)
            prop(pp, "w:spacing", w_before=240 if level and level > 1 else 0, w_after=240 if level and level > 1 else 360, w_line=360, w_lineRule="auto")
            prop(pp, "w:keepNext")
            if structural or level == 1: prop(pp, "w:pageBreakBefore",w_val=1)
            for r in p.findall("w:r", NS): prop(prop(r, "w:rPr"), "w:b", w_val=int(rules.get('table_header_bold',False)) if header_row else 1)
        elif p in bib:
            pass
        elif formula:
            equation_number += 1
            for para in list(p.findall("m:oMathPara", NS)):
                index = p.index(para)
                for math in list(para.findall("m:oMath", NS)): p.insert(index, math); index += 1
                p.remove(para)
            label = re.search(r"\((\d+)\)", text(p))
            label = label[1] if label else str(equation_number)
            # Retain math objects, anchors and bookmarks; replace only layout runs.
            for r in list(p.findall("w:r", NS)): p.remove(r)
            pp = ppr(p); remove(pp, "w:tabs")
            prop(pp, "w:ind", w_left=0, w_right=0, w_firstLine=0)
            prop(pp, "w:spacing", w_before=0, w_after=0, w_line=240, w_lineRule="auto")
            prop(pp, "w:jc", w_val="left")
            tabs = prop(pp, "w:tabs"); tabs.extend([el("w:tab", w_val="center", w_pos=4479), el("w:tab", w_val="right", w_pos=9354)])
            tab = el("w:r"); tab.append(el("w:tab")); p.insert(list(p).index(p.find("m:oMath", NS)), tab)
            number_run = run(f"({label})"); number_run.insert(0, el("w:tab")); p.append(number_run)
            for adjacent, before_flag in [(p.getprevious(), True), (p.getnext(), False)]:
                if not is_blank(adjacent):
                    adjacent = el("w:p")
                    if before_flag: p.addprevious(adjacent)
                    else: p.addnext(adjacent)
                    issues.append(Issue("fix", "equation_blank", "Добавить пустую строку около формулы.", location))
                bp = ppr(adjacent)
                prop(bp, "w:spacing", w_before=0, w_after=0, w_line=240, w_lineRule="auto")
                prop(bp, "w:ind", w_firstLine=0)
                font(prop(bp, "w:rPr"), rules["font"], rules["equation_blank_pt"])
            convert_indices(p, rules, rules["equation_pt"], issues, location)
        else:
            pp = ppr(p)
            if picture:
                prop(pp, "w:jc", w_val="center"); prop(pp, "w:keepNext"); prop(pp, "w:keepLines")
                prop(pp, "w:ind", w_firstLine=0)
                prop(pp, 'w:spacing', w_before=0,w_after=0,w_line=240,w_lineRule='auto')
            elif caption:
                is_table_caption = value.startswith("Таблица") or name in ("table caption", "подпись таблицы")
                prop(pp, "w:jc", w_val="left" if is_table_caption else "center")
                prop(pp, "w:ind", w_left=0, w_right=0, w_firstLine=0)
                prop(pp, "w:spacing", w_before=0, w_after=0, w_line=240, w_lineRule="auto")
                prop(pp, "w:keepLines")
                if is_table_caption: prop(pp, "w:keepNext")
                else: remove(pp, "w:keepNext")
            elif not is_blank(p):
                line = 240 if table or code else round(240 * rules["body_line"])
                prop(pp, "w:spacing", w_before=0, w_after=0, w_line=line, w_lineRule="auto")
                numeric=bool(re.fullmatch(r'[-−]?\d+(?:[.,]\d+)?\s*%?',value))
                prop(pp, "w:jc", w_val="center" if table and (numeric or header_row) else "left" if table or code else "both")
                if pp.find("w:numPr", NS) is None:
                    prop(pp, "w:ind", w_left=0, w_right=0, w_firstLine=0 if table or code else round(rules["first_line_cm"] * 1440 / 2.54))
            if not code and not picture:
                round_paragraph(p, rules, issues, location)
                convert_indices(p, rules, rules["table_pt"] if table else rules["body_pt"], issues, location)
        if not code and p not in bib and p not in toc and not level and not structural:
            for t in p.xpath('.//m:t',namespaces=NS):
                t.text, skipped = round_text(t.text or '',rules['decimal_places'],rules['tiny_values'])
                for tiny in skipped: issues.append(Issue('warning','tiny_decimal',f'{tiny} оставлено: округление обнулит значение.',location))
        pt = rules["table_pt"] if table else rules["caption_pt"] if caption else rules["code_pt"] if code else rules["equation_pt"] if formula else rules["body_pt"]
        for r in p.findall("w:r", NS):
            family = "Consolas" if code else rules["font"]
            # Preserve inline code (literal parameter names and paths).
            if code_run(r) and not code: continue
            font(prop(r, "w:rPr"), family, pt)
            if caption:
                for flag in ('w:i','w:iCs','w:b','w:bCs'):prop(prop(r,'w:rPr'),flag,w_val=0)
        for mr in p.xpath(".//m:r", namespaces=NS): font(prop(mr, "w:rPr"), "Cambria Math", rules['equation_pt'])
        for rp in p.xpath('.//m:ctrlPr/w:rPr',namespaces=NS):font(rp,'Cambria Math',rules['equation_pt'])
        if before != E.tostring(p): issues.append(Issue("fix", "paragraph", "Привести абзац к правилам оформления.", location))
    # Formula spacer paragraphs are normalized last (body pass must not overwrite their single spacing).
    for p in list(pkg.document.findall(".//w:p", NS)):
        if not display_math(p): continue
        for direction in (-1, 1):
            spacer = p.getprevious() if direction < 0 else p.getnext()
            if not is_blank(spacer): continue
            pp = ppr(spacer)
            prop(pp, "w:spacing", w_before=0, w_after=0, w_line=240, w_lineRule="auto")
            font(prop(pp, "w:rPr"), rules["font"], rules["equation_blank_pt"])
            extra = spacer.getprevious() if direction < 0 else spacer.getnext()
            while is_blank(extra):
                following = extra.getprevious() if direction < 0 else extra.getnext()
                extra.getparent().remove(extra); extra = following
                issues.append(Issue("fix", "equation_extra_blank", "Убрать лишнюю пустую строку у формулы."))
    # One single-spaced blank before an image and after its caption, never between them.
    for picture in list(pkg.document.findall('.//w:p',NS)):
        if picture in cover or not picture.xpath('.//w:drawing',namespaces=NS):continue
        if text(picture).strip():
            issues.append(Issue('manual','picture_mixed','Рисунок и текст находятся в одном абзаце; отделите их вручную.'));continue
        caption=picture.getnext()
        while is_blank(caption):
            following=caption.getnext();caption.getparent().remove(caption);caption=following
            issues.append(Issue('fix','picture_caption_gap','Убрать пустую строку между рисунком и подписью.'))
        is_caption=caption is not None and caption.tag==W+'p' and (re.match(r'^Рисунок\s+\d+',text(caption).strip()) or pkg.style_name(caption) in ('caption','image caption','подпись рисунка'))
        if not is_caption:issues.append(Issue('manual','picture_caption_missing','Не найдена подпись сразу под рисунком.'))
        end=caption if is_caption else picture
        for anchor,direction in [(picture,-1),(end,1)]:
            spacer=anchor.getprevious() if direction<0 else anchor.getnext()
            if not is_blank(spacer):
                spacer=el('w:p')
                if direction<0:anchor.addprevious(spacer)
                else:anchor.addnext(spacer)
                issues.append(Issue('fix','picture_blank','Добавить пустую строку перед рисунком / после подписи.'))
            before=E.tostring(spacer);pp=ppr(spacer)
            prop(pp,'w:spacing',w_before=0,w_after=0,w_line=240,w_lineRule='auto')
            prop(pp,'w:ind',w_left=0,w_right=0,w_firstLine=0)
            font(prop(pp,'w:rPr'),rules['font'],rules.get('illustration_blank_pt',rules['body_pt']))
            if direction<0:prop(pp,'w:keepNext')
            else:remove(pp,'w:keepNext')
            if before!=E.tostring(spacer):issues.append(Issue('fix','picture_blank_style','Установить одинарный интервал пустой строки у рисунка.'))
            extra=spacer.getprevious() if direction<0 else spacer.getnext()
            while is_blank(extra):
                following=extra.getprevious() if direction<0 else extra.getnext()
                extra.getparent().remove(extra);extra=following
                issues.append(Issue('fix','picture_extra_blank','Убрать лишнюю пустую строку у рисунка.'))
    for table in pkg.document.findall(".//w:tbl", NS):
        row = table.find("w:tr", NS)
        if row is not None:
            before = E.tostring(row); prop(prop(row, "w:trPr"), "w:tblHeader")
            for r in row.xpath(".//w:r|.//m:r", namespaces=NS):
                for flag in ('w:b','w:bCs'):prop(prop(r,'w:rPr'),flag,w_val=int(rules.get('table_header_bold',False)))
            for p in row.findall('.//w:p',NS):prop(ppr(p),'w:jc',w_val='center')
            if before != E.tostring(row): issues.append(Issue("fix", "table_header", "Оформить повторяемую шапку таблицы; начертание из правил."))
    if toc or pkg.document.xpath(".//w:instrText[contains(., 'TOC')]", namespaces=NS):
        issues.append(Issue("manual", "fields", "Обновите содержание в Word (есть отдельная кнопка); страницы вычисляет Word."))
    if pkg.document.xpath(".//w:txbxContent", namespaces=NS):
        issues.append(Issue("warning", "textboxes", "Документ содержит текстовые поля: проверьте их размещение вручную."))
    issues.append(Issue("manual", "visual", "Проверьте переносы страниц, читаемость рисунков и смысл формул. Формальная проверка не заменяет просмотр."))
    return issues


def process(source, output=None, rules_path=None, overwrite=False):
    source = Path(source).resolve(); original_hash = hashlib.sha256(source.read_bytes()).hexdigest()
    pkg = Package(source); rules = load_rules(rules_path); issues = transform(pkg, rules)
    result = {"input": str(source), "source_sha256": original_hash, "output": None,
              "issues": [asdict(i) for i in issues], "mode": "check" if output is None else "fix"}
    if output is not None:
        if any(i.code == "tracked_changes" for i in issues): raise ValueError(issues[0].message)
        result["output"] = str(pkg.save(output, overwrite))
        after = transform(Package(output), rules)
        after.extend(i for i in issues if i.code=='reference_metadata')
        result["remaining"] = [asdict(i) for i in after]
        result["media_preserved"] = True
    assert hashlib.sha256(source.read_bytes()).hexdigest() == original_hash, "Изменился исходник"
    result["needs_fixes"] = sum(i["kind"] == "fix" for i in result.get("remaining", result["issues"]))
    result["errors"] = sum(i["kind"] == "error" for i in result.get("remaining", result["issues"]))
    return result


def write_report(result, destination):
    destination = Path(destination); destination.parent.mkdir(parents=True, exist_ok=True)
    destination.with_suffix(".json").write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
    esc = lambda v: html.escape(str(v))
    sections = []
    for key, title in [("issues", "Найдено / исправлено"), ("remaining", "Осталось проверить")]:
        if key not in result: continue
        rows = "".join(f'<tr><td>{esc(i["kind"])}</td><td>{esc(i["message"])}</td><td>{esc(i["location"])}</td></tr>' for i in result[key])
        sections.append(f"<h2>{title}</h2><table><tr><th>Тип</th><th>Проверка</th><th>Место</th></tr>{rows}</table>")
    page = f'''<!doctype html><meta charset="utf-8"><title>Проверка отчёта</title>
<style>body{{font:16px/1.5 system-ui;max-width:1100px;margin:40px auto;padding:0 20px}}table{{border-collapse:collapse;width:100%}}td,th{{border:1px solid #ccc;padding:8px;text-align:left}}h1{{font-size:26px}}</style>
<h1>Проверка отчёта</h1><p>{esc(result['input'])}</p>
<p>Осталось формальных правок: {result['needs_fixes']}; ошибок: {result['errors']}.</p>
<p>Ручной просмотр страниц и проверка содержания нужны даже при отсутствии формальных замечаний.</p>{''.join(sections)}'''
    destination.with_suffix(".html").write_text(page, encoding="utf-8")
    return destination.with_suffix(".html")
