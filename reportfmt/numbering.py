"""A stable, style-linked Word multilevel list using the user's two levels."""
from lxml import etree as E


def configure(pkg,rules,issues):
    from .engine import W,NS,el,prop,ppr,font,Issue
    name='ReportFormatterHeadings'
    if pkg.numbering is None:pkg.numbering=el('w:numbering')
    tree=pkg.numbering;before=E.tostring(tree)+E.tostring(pkg.styles)
    abstract=next((x for x in tree.findall('w:abstractNum',NS) if x.find('w:name',NS) is not None and x.find('w:name',NS).get(W+'val')==name),None)
    if abstract is None:
        aid=max([-1]+[int(x.get(W+'abstractNumId')) for x in tree.findall('w:abstractNum',NS)])+1
        abstract=el('w:abstractNum',w_abstractNumId=aid)
        # Abstract definitions precede concrete instances in numbering.xml.
        first=tree.find('w:num',NS)
        if first is None:tree.append(abstract)
        else:tree.insert(tree.index(first),abstract)
    aid=abstract.get(W+'abstractNumId')
    num=next((x for x in tree.findall('w:num',NS) if x.find('w:abstractNumId',NS) is not None and x.find('w:abstractNumId',NS).get(W+'val')==aid),None)
    if num is None:
        num=el('w:num',w_numId=max([0]+[int(x.get(W+'numId')) for x in tree.findall('w:num',NS)])+1)
        num.append(el('w:abstractNumId',w_val=aid));tree.append(num)
    nid=num.get(W+'numId')
    for child in list(abstract):abstract.remove(child)
    abstract.extend([el('w:multiLevelType',w_val='multilevel'),el('w:name',w_val=name)])
    for index in range(2):
        style=next((s for s in pkg.style_map.values() if s.find('w:name',NS) is not None and s.find('w:name',NS).get(W+'val','').lower() in (f'heading {index+1}',f'заголовок {index+1}')),None)
        if style is None:
            style=el('w:style',w_type='paragraph',w_styleId=f'Heading{index+1}')
            style.extend([el('w:name',w_val=f'heading {index+1}'),el('w:basedOn',w_val='Normal')]);pkg.styles.append(style);pkg.style_map[style.get(W+'styleId')]=style
        sid=style.get(W+'styleId');lvl=el('w:lvl',w_ilvl=index)
        lvl.extend([el('w:start',w_val=1),el('w:numFmt',w_val='decimal')])
        # Omitted lvlRestart means restart after the previous level (ISO 29500).
        # Word suppresses the second-level number for an explicit value 1 here.
        lvl.extend([el('w:pStyle',w_val=sid),el('w:suff',w_val='tab'),el('w:lvlText',w_val='%1' if index==0 else '%1.%2'),el('w:lvlJc',w_val='left')])
        pp=prop(lvl,'w:pPr');prop(pp,'w:ind',w_left=0,w_firstLine=0 if index==0 else 709)
        font(prop(lvl,'w:rPr'),rules['font'],rules['body_pt']);abstract.append(lvl)
        pp=prop(style,'w:pPr');np=prop(pp,'w:numPr');prop(np,'w:ilvl',w_val=index);prop(np,'w:numId',w_val=nid)
        prop(pp,'w:outlineLvl',w_val=index);prop(pp,'w:ind',w_left=0,w_firstLine=0 if index==0 else 709)
    if before!=E.tostring(tree)+E.tostring(pkg.styles):issues.append(Issue('fix','heading_numbering','Связать двухуровневый список 1 / 1.1 со стилями заголовков.'))
    return nid
