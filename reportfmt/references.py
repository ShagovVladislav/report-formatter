"""The web-reference convention agreed for these reports; no network requests."""
import re
from datetime import date, datetime
from urllib.parse import urlsplit, unquote

URL = re.compile(r'https?://[^\s<>]+')
HOSTS = {'pandas.pydata.org':'pandas', 'python-docx.readthedocs.io':'python-docx',
         'pandoc.org':'Pandoc', 'docs.python.org':'Python', 'numpy.org':'NumPy',
         'docs.scipy.org':'SciPy', 'scipy.org':'SciPy', 'matplotlib.org':'Matplotlib',
         'scikit-learn.org':'scikit-learn', 'docs.opencv.org':'OpenCV', 'github.com':'GitHub'}


def access_date(value=None):
    if not value: return date.today().strftime('%Y.%m.%d')
    for pattern in ('%Y.%m.%d', '%d.%m.%Y', '%Y-%m-%d', '%d/%m/%Y'):
        try: return datetime.strptime(str(value).strip(), pattern).strftime('%Y.%m.%d')
        except ValueError: pass
    raise ValueError(f'Некорректная дата обращения: {value}. Нужна дата ГГГГ.ММ.ДД.')


def format_web(title, site, url, accessed=None, extra=''):
    if urlsplit(url).scheme not in ('http','https') or not urlsplit(url).netloc:
        raise ValueError('В источнике нужен полный URL http:// или https://.')
    if not str(title).strip() or not str(site).strip():
        raise ValueError('Для электронного источника укажите title и site.')
    value=f'{str(title).strip().rstrip(".")} [Электронный ресурс] // {str(site).strip()} URL: {url} (дата обращения: {access_date(accessed)}).'
    return value + (' ' + extra.strip() if extra.strip() else '')


def record_text(record, default_date=None):
    if 'url' in record:
        return format_web(record.get('title',''),record.get('site',''),record['url'],record.get('accessed') or default_date,record.get('extra',''))
    if 'text' not in record: raise ValueError('Источник должен содержать text либо title, site и url.')
    return normalize_web(record['text'],default_date)[0]


def normalize_web(value, default_date=None, overrides=None):
    """Keep print records; infer only missing web metadata and expose that inference."""
    match=URL.search(value)
    if not match: return value, False
    url=match[0].rstrip('.,;')
    before=value[:match.start()].strip()
    tail=value[match.start()+len(url):].strip()
    stamp=re.search(r'\(?дата\s+обращения\s*:\s*([\d./-]+)\)?\.?',tail,re.I)
    accessed=stamp[1] if stamp else default_date
    extra=(tail[:stamp.start()]+tail[stamp.end():]).strip(' .;') if stamp else tail.strip(' .;')
    canonical=re.fullmatch(r'(.+?)\s*\[Электронный ресурс\]\s*//\s*(.*?)\s*URL\s*:\s*',before,re.I)
    if canonical:
        return format_web(canonical[1],canonical[2],url,accessed,extra),False
    host=urlsplit(url).hostname or ''
    site=HOSTS.get(host,host.removeprefix('www.'))
    title=re.sub(r'\s*(?:URL|Режим доступа)\s*:\s*$','',before,flags=re.I)
    title=re.sub(r'\[Электронный ресурс\]','',title,flags=re.I).strip(' .;:/—–-')
    if '//' in title:
        title,site=map(str.strip,title.split('//',1))
    elif title.lower().startswith(site.lower()+'. '):
        title=title[len(site)+2:].strip()
    elif title.lower().startswith(site.lower()+' — '):
        title=title[len(site)+3:].strip()
    # API pages identify themselves in their URL; generic labels are less specific.
    page=unquote(urlsplit(url).path.rsplit('/',1)[-1]).removesuffix('.html')
    if host in HOSTS and page.startswith(('pandas.','numpy.','scipy.','matplotlib.','sklearn.')):
        title=page
    if not title: title=page or site
    metadata=(overrides or {}).get(url,{})
    title=metadata.get('title',title);site=metadata.get('site',site)
    return format_web(title,site,url,accessed,extra),not bool(metadata)
