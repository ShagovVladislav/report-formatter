"""Translate balanced, unambiguous Unicode report equations to LaTeX for Pandoc OMML."""
import re
import unicodedata

SUBS=dict(zip('₀₁₂₃₄₅₆₇₈₉ₓᵧₙₐₑₒₚₛₜₗₘₕᵢⱼᵣᵤᵥₖ','0123456789xynaeopstlmhijruvk'))
SUPS={c:unicodedata.normalize('NFKC',c) for c in '⁰¹²³⁴⁵⁶⁷⁸⁹⁻⁺ⁿᵏᵐᵢ'}
FUNCTIONS={'ln','log','exp','sin','cos','tan','min','max','sqrt'}
GROUPS={'(':')','[':']','{':'}'}
OPERATORS={'−':'-','·':r'\cdot ','⋅':r'\cdot ','×':r'\times ','π':r'\pi ','μ':r'\mu ','∞':r'\infty ','′':"'",'″':"''",'∑':r'\sum ','Σ':r'\sum ','∏':r'\prod '}


def group_end(value,start):
    stack=[]
    for i in range(start,len(value)):
        char=value[i]
        if char in GROUPS:stack.append(GROUPS[char])
        elif char in ')]}':
            if not stack or stack.pop()!=char:raise ValueError('Несогласованные скобки в формуле.')
            if not stack:return i
    raise ValueError('Не закрыта скобка в формуле.')


def top_positions(value,characters):
    positions=[];i=0
    while i<len(value):
        if value[i] in GROUPS:i=group_end(value,i)+1;continue
        if value[i]=='|':
            end=value.find('|',i+1)
            if end<0:raise ValueError('Не закрыт знак модуля.')
            i=end+1;continue
        if value[i] in ')]}':raise ValueError('Лишняя закрывающая скобка в формуле.')
        if value[i] in characters:positions.append(i)
        i+=1
    return positions


def to_latex(value):
    value=value.strip()
    if not value:raise ValueError('Пустой операнд в формуле.')
    # Split at low-precedence operators first, respecting brackets and decimal commas.
    for chars in (',','=<>≤≥','+−-','/'):
        positions=top_positions(value,chars)
        if chars==',':positions=[i for i in positions if not (i and i+1<len(value) and value[i-1].isdigit() and value[i+1].isdigit())]
        if chars=='+−-':positions=[i for i in positions if i and value[:i].rstrip()[-1:] not in ('','+','-','−','*','/','^','_','=')]
        if positions:
            if chars=='/':
                i=positions[-1]
                return r'\frac{'+to_latex(value[:i])+'}{'+to_latex(value[i+1:])+'}'
            pieces=[];start=0
            for i in positions:
                pieces.extend([to_latex(value[start:i]),{',':r',\quad ','≤':r'\le ','≥':r'\ge ','−':'-'}.get(value[i],value[i])]);start=i+1
            pieces.append(to_latex(value[start:]));return ''.join(pieces)
    out=[];i=0
    while i<len(value):
        char=value[i]
        if char.isspace():out.append(' ');i+=1;continue
        if char=='√':
            i+=1
            while i<len(value) and value[i].isspace():i+=1
            if i>=len(value):raise ValueError('У корня нет подкоренного выражения.')
            if value[i] in GROUPS:
                end=group_end(value,i);inside=value[i+1:end];i=end+1
            else:
                match=re.match(r'(?:\d+(?:[.,]\d+)?|[A-Za-zΑ-ω])(?:['+''.join(SUBS)+''.join(SUPS)+r']+)?',value[i:])
                if not match:raise ValueError('Не удалось определить область корня.')
                inside=match[0];i+=len(inside)
            out.append(r'\sqrt{'+to_latex(inside)+'}');continue
        if char in GROUPS:
            end=group_end(value,i);inside=to_latex(value[i+1:end]);closing=GROUPS[char]
            out.append('{'+inside+'}' if char=='{' else r'\left'+char+inside+r'\right'+closing);i=end+1;continue
        if char=='|':
            end=value.find('|',i+1)
            if end<0:raise ValueError('Не закрыт знак модуля.')
            out.append(r'\left|'+to_latex(value[i+1:end])+r'\right|');i=end+1;continue
        if char in SUBS or char in SUPS:
            mapping=SUBS if char in SUBS else SUPS;end=i+1
            while end<len(value) and value[end] in mapping:end+=1
            if not out:raise ValueError('Индекс или степень без основания.')
            out.append(('_' if mapping is SUBS else '^')+'{'+''.join(mapping[c] for c in value[i:end])+'}');i=end;continue
        if char in '_^':
            sign=char;i+=1
            if i>=len(value):raise ValueError('Пустой индекс или степень.')
            if value[i]=='{':end=group_end(value,i);inside=value[i+1:end];i=end+1
            else:
                match=re.match(r'[+−-]?(?:\d+|[A-Za-zΑ-ωА-Яа-яЁё]+)',value[i:])
                if not match:raise ValueError('Непонятная запись индекса или степени.')
                inside=match[0];i+=len(inside)
            out.append(sign+'{'+to_latex(inside)+'}');continue
        if char in OPERATORS:out.append(OPERATORS[char]);i+=1;continue
        if char.isdigit():
            match=re.match(r'\d+(?:[.,]\d+)?',value[i:]);out.append(match[0]);i+=len(match[0]);continue
        if char.isalpha():
            match=re.match(r'[A-Za-zΑ-ωА-Яа-яЁё]+',value[i:])
            if not match:raise ValueError('Неподдерживаемая буква в формуле.')
            word=match[0];i+=len(word)
            if word in FUNCTIONS:out.append('\\'+word+' ')
            elif len(word)==1:out.append(word)
            elif word.isupper():out.append(r'\mathrm{'+word+'}')
            elif len(word)<=3 and word.isascii() and word.lower() not in ('the','and','for','or','in','on','is','of','to','as','are'):out.append(word)
            else:raise ValueError('В математической записи обнаружен обычный текст.')
            continue
        if char in '+-*±:;!':out.append(r'\cdot ' if char=='*' else char);i+=1;continue
        raise ValueError('Не удалось распознать символ в формуле: '+char)
    return ''.join(out)


def complete_formula(value,pieces):
    """Return (start,end,LaTeX) only for a complete complex equation, excluding its number."""
    if '=' not in value or not re.search(r'[√Σ∑∏|′·]',value):return None
    start=len(value)-len(value.lstrip());end=len(value.rstrip())
    label=re.search(r'(?:\s+|\\|(?<=[)\]²³⁴⁵⁶⁷⁸⁹]))\(\d+\)\s*$',value)
    if len(pieces)>1:
        last=pieces[-1]
        if re.fullmatch(r'\s*\\?\(\d+\)\s*',last[2]):end=last[0]
    if label:end=min(end,label.start())
    body=value[start:end].strip().rstrip('.,;');end=start+len(body)
    # Do not absorb a source citation into an equation.
    if re.search(r'(?<!√)\[\d+(?:\s*[,;–-]\s*\d+)*\]',body):return None
    try:latex=to_latex(body)
    except ValueError:return None
    return start,end,latex
