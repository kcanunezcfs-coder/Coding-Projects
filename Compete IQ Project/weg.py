"""Download public WEG PDFs from reviewed links or optional Brave Search API."""
import csv, os, re, time, hashlib, json
from pathlib import Path
from urllib.parse import urlsplit, unquote
import requests
from openpyxl import load_workbook, Workbook

BASE = Path(__file__).resolve().parent
ROOT = BASE / 'WEG'
EXCEL = BASE / 'Asset Product List(3).xlsx'
MANIFEST = BASE / 'weg_document_links.csv'
CATEGORIES = ('Brochure', 'Catalogue', 'Manual', 'Datasheet')
TEST_LIMIT = 0
MAX_API_REQUESTS = 950
SEARCH_RESULTS_PER_QUERY = 20
API_REQUESTS = 0
SEARCH_TERMS = {
    "Catalogue": ["catalog", "catalogue", "product catalog"],
    "Brochure": ["brochure", "flyer", "leaflet"],
    "Manual": ["user manual", "programming manual", "installation guide", "communication manual", "quick guide"],
    "Datasheet": ["datasheet", "technical data"]
}
DELAY = 5
SEARCH_KEY = os.getenv('BRAVE_SEARCH_API_KEY', '')
SEEDS = [
 ('CFW100 G2','Catalogue','https://static.weg.net/medias/downloadcenter/h20/hc9/WEG-lv-variable-frequency-drives-and-soft-starters-50099431-en.pdf'),
 ('CFW100 G2','Catalogue','https://static.weg.net/medias/downloadcenter/he6/hc7/WEG-cfw100-mini-drives-folleto-50043082-catalogo-ingles.pdf'),
]

def products():
    wb = load_workbook(EXCEL, read_only=True, data_only=True)
    try:
        rows = iter(wb.worksheets[0].values)
        header = next(rows)
        ix = {str(v).strip().lower(): i for i,v in enumerate(header) if v is not None}
        result = []
        for row in rows:
            def cell(name):
                i = ix[name]
                return str(row[i] or '').strip() if i < len(row) else ''
            if cell('competitor').lower() == 'weg' and cell('product name') and not cell('product name').isdigit():
                result.append(cell('product name'))
        return list(dict.fromkeys(result))
    finally:
        wb.close()

def allowed(url):
    u = urlsplit(url)
    return u.scheme == 'https' and u.hostname == 'static.weg.net' and u.path.lower().endswith('.pdf')

def english(url):
    s = unquote(urlsplit(url).path).lower().rsplit('/',1)[-1][:-4]
    return bool(re.search(r'[-_](en|english|ingles|inglês)(?:[-_]us|[-_]gb)?$',s)) and not bool(re.search(r'[-_](pt|es|de|fr|zh|it)(?:[-_]|$)',s))

def discover(product, category, session):
    global API_REQUESTS
    if not SEARCH_KEY:
        return []
    model = re.sub(r'\s+(G2|Series)$', '', product, flags=re.I).strip()
    cache = BASE / 'WEG_Search_Cache'
    cache.mkdir(exist_ok=True)
    pattern = r'(?<![a-z0-9])' + r'[-_\s]*'.join(map(re.escape, re.findall(r'[a-z0-9]+', model.lower()))) + r'(?![a-z0-9])'
    patterns = {
        'Catalogue': r'catalog|catalogue|catálogo|catalogo',
        'Brochure': r'brochure|flyer|leaflet|folleto',
        'Manual': r'manual|guide|instructions',
        'Datasheet': r'data[-_ ]?sheet|technical[-_ ]data'
    }
    out = []
    seen = set()
    for term in SEARCH_TERMS[category]:
        query = f'site:static.weg.net "{model}" {term} filetype:pdf'
        key = hashlib.sha256((query + '|en|20').encode()).hexdigest()
        file = cache / (key + '.json')
        print('  Searching:', query, flush=True)
        data = None
        if file.exists():
            try:
                data = json.loads(file.read_text(encoding='utf-8'))
                print('    Cache hit (no API charge)')
            except (OSError, ValueError):
                pass
        if data is None:
            if API_REQUESTS >= MAX_API_REQUESTS:
                raise RuntimeError('API request limit reached. Rerun to resume using cached results.')
            API_REQUESTS += 1
            print(f'    API request {API_REQUESTS}/{MAX_API_REQUESTS}', flush=True)
            try:
                r = session.get('https://api.search.brave.com/res/v1/web/search', headers={'X-Subscription-Token': SEARCH_KEY, 'Accept': 'application/json'}, params={'q': query, 'count': SEARCH_RESULTS_PER_QUERY, 'search_lang': 'en'}, timeout=60)
                if r.status_code in (401, 403, 429):
                    raise RuntimeError(f'API HTTP {r.status_code}; stopping. Check credentials or quota.')
                r.raise_for_status()
                data = r.json()
                file.write_text(json.dumps(data), encoding='utf-8')
            finally:
                time.sleep(DELAY)
        results = data.get('web', {}).get('results', [])
        print(f'    Results found: {len(results)}')
        for item in results:
            url = item.get('url', '').split('#')[0]
            if url in seen:
                continue
            seen.add(url)
            filename = unquote(urlsplit(url).path).rsplit('/', 1)[-1]
            text = (filename + ' ' + item.get('title', '')).lower()
            foreign = re.search(r'[-_](pt|es|de|fr|it|zh|ru)(?=[-_.]|$)', filename.lower())
            marker = re.search(r'(?:^|[-_ ])(en|english|ingles|inglês|inglese)(?=[-_. ]|$)', text)
            if not allowed(url):
                reason = 'not an official PDF URL'
            elif not re.search(pattern, text):
                reason = 'different product'
            elif foreign or not marker:
                reason = 'English not verified'
            elif not re.search(patterns[category], text):
                reason = 'different category'
            else:
                out.append(url)
                print('    Accepted:', filename)
                continue
            print(f'    Skipped ({reason}): {filename}')
    print(f'  Unique {category} PDFs: {len(out)}', flush=True)
    return out

def download(session, url, folder, product, category, hashes):
    if not allowed(url): print('  Skipped non-official PDF URL:',url); return
    temp=folder / '.partial_download'
    try:
        with session.get(url,stream=True,timeout=(25,120),allow_redirects=False) as r:
            if r.status_code in (403,429): raise PermissionError(f'HTTP {r.status_code}: access denied or rate limited; stopping downloads.')
            if 300 <= r.status_code < 400: print('  Redirect skipped; review destination manually:',url); return
            r.raise_for_status()
            h=hashlib.sha256()
            with temp.open('wb') as f:
                for chunk in r.iter_content(65536):
                    f.write(chunk); h.update(chunk)
            with temp.open('rb') as f:
                if not f.read(1024).lstrip().startswith(b'%PDF-'): print('  Not a PDF:',url); return
            digest=h.hexdigest()
            if digest in hashes: print('  Duplicate skipped:',url); return
            n=1
            while (folder/f'{product}_{category} {n}.pdf').exists(): n+=1
            dest=folder/f'{product}_{category} {n}.pdf'
            temp.replace(dest); hashes.add(digest)
            print('  Saved:',dest.resolve(),flush=True)
    finally:
        temp.unlink(missing_ok=True)
        time.sleep(DELAY)

def summary(names):
    wb=Workbook(); ws=wb.active; ws.title='WEG'; ws.append(['Product',*CATEGORIES])
    for name in names:
        ws.append([name,*[sum(1 for f in (ROOT/name/c).glob('*.pdf') if f.is_file()) for c in CATEGORIES]])
    wb.save(ROOT/'WEG_Summary.xlsx')

def main():
    names=products(); ROOT.mkdir(exist_ok=True)
    print('WEG products:',len(names),flush=True)
    for name in names:
        for c in CATEGORIES: (ROOT/name/c).mkdir(parents=True,exist_ok=True)
    if not MANIFEST.exists():
        with MANIFEST.open('w',newline='',encoding='utf-8') as f:
            w=csv.writer(f); w.writerow(['Product','Category','URL','Language']); w.writerows([(*s,'English') for s in SEEDS])
    with MANIFEST.open(encoding='utf-8-sig',newline='') as f: records=list(csv.DictReader(f))
    session=requests.Session(); session.headers['User-Agent']='WEG-document-collector/1.0'
    if not SEARCH_KEY: print('No search API key: downloading reviewed manifest links only.')
    try:
        for i,name in enumerate(names[:TEST_LIMIT or None],1):
            print(f'[{i}/{len(names[:TEST_LIMIT or None])}] {name}',flush=True)
            hashes={hashlib.sha256(p.read_bytes()).hexdigest() for p in (ROOT/name).rglob('*.pdf')}
            for c in CATEGORIES:
                urls=[r['URL'].strip().split('#')[0] for r in records if r['Product'].strip().casefold()==name.casefold() and r['Category'].strip().casefold()==c.casefold() and r['Language'].strip().lower()=='english']
                if SEARCH_KEY:
                    try: urls+=discover(name,c,session)
                    except requests.RequestException as e: print('  Search failed:',e)
                for url in dict.fromkeys(urls):
                    try: download(session,url,ROOT/name/c,name,c,hashes)
                    except requests.RequestException as e: print('  Download failed:',e)
            summary(names)
    except (PermissionError,RuntimeError) as e: print(e)
    finally:
        summary(names); session.close()
        print('API requests used this run:', API_REQUESTS)
        print('Summary:',ROOT/'WEG_Summary.xlsx')

if __name__=='__main__': main()
