import re, hashlib, time
from pathlib import Path
from urllib.parse import urlparse, urldefrag
from io import BytesIO
from collections import deque
from openpyxl import load_workbook, Workbook
from playwright.sync_api import sync_playwright
from pypdf import PdfReader
from langdetect import detect, DetectorFactory
DetectorFactory.seed = 0
BASE = Path(__file__).resolve().parent
EXCEL_FILE = BASE / 'Asset Product List(3).xlsx'
OUTPUT = BASE / 'Siemens'
HEADLESS = False
TEST_LIMIT = 1  # 1 to test first product; 0 for all
MAX_PAGES = 100
MAX_DEPTH = 3
CATEGORIES = ['Datasheet', 'Manual', 'Brochure', 'Catalogue']

def category(text):
    for cat, pattern in [('Datasheet',r'data[ -]?sheet'),('Manual',r'manual|operating instructions|installation instructions|equipment instructions|function instructions'),('Brochure',r'brochure|flyer|leaflet'),('Catalogue',r'catalog(?:ue)?')]:
        if re.search(pattern,text,re.I): return cat

def clean(s): return re.sub(r'[<>:"/\\|?*]', '_', s).strip(' .') or 'Unknown'
def official(url):
    host = (urlparse(url).hostname or '').lower()
    return urlparse(url).scheme in ('http','https') and (host=='siemens.com' or host.endswith('.siemens.com'))
def products():
    w=load_workbook(EXCEL_FILE,read_only=True,data_only=True)
    rows=w.active.values
    ix={str(v).strip():i for i,v in enumerate(next(rows)) if v is not None}
    keys=['Competitor','Product Name','Link']; end=max(ix[k] for k in keys)
    out=[]
    for row in rows:
        if len(row)<=end: continue
        vendor,name,url=(row[ix[k]] for k in keys)
        if str(vendor).strip().lower()=='siemens' and name and url:
            out.append((str(name).strip(),str(url).strip()))
    w.close(); return list(dict.fromkeys(out))

def english_pdf(data):
    try:
        reader=PdfReader(BytesIO(data)); n=len(reader.pages)
        indices=sorted(set(range(min(n,5))) | ({n//2} if n else set()))
        sample=' '.join(reader.pages[i].extract_text() or '' for i in indices)[:20000]
        return len(sample)>120 and detect(sample)=='en'
    except Exception: return False

def save(data,folder,cat,name,hashes):
    if not data.startswith(b'%PDF-'): return False
    if not english_pdf(data):
        print('    Skipped: English PDF not verified'); return False
    h=hashlib.sha256(data).hexdigest()
    if h in hashes: print('    Duplicate skipped'); return False
    i=1
    while (folder/cat/f'{clean(name)}_{cat} {i}.pdf').exists(): i+=1
    path=folder/cat/f'{clean(name)}_{cat} {i}.pdf'; path.write_bytes(data); hashes.add(h)
    print(f'    Saved: {path.resolve()}',flush=True); return True

def fetch(context,url,referer):
    try:
        r=context.request.get(url,headers={'Referer':referer},timeout=90000)
        if r.ok and official(r.url):
            data=r.body()
            if data.startswith(b'%PDF-'): return data
        r.dispose()
    except Exception as e: print('    Request failed:',str(e)[:180])
    return None

def cookies(page):
    for name in ['Accept all','Accept All','Accept all cookies','Allow all']:
        try:
            b=page.get_by_role('button',name=name,exact=True).first
            if b.is_visible(): b.click(timeout=2000); break
        except Exception: pass

def load(page,url,product_page=False):
    page.goto(url,wait_until='domcontentloaded',timeout=120000)
    print('  Waiting for website to render...',flush=True)
    try: page.wait_for_load_state('load',timeout=60000)
    except Exception: pass
    cookies(page)
    page.wait_for_timeout(15000 if product_page else 3000)
    cookies(page)
    print('  Loaded URL:',page.url,flush=True)
    if not product_page: return
    print('  Scrolling slowly to resources...',flush=True)
    for attempt in range(100):
        bottom=page.evaluate('''() => {
            const root=document.scrollingElement || document.documentElement;
            window.scrollBy(0,650);
            return root.scrollTop+window.innerHeight >= root.scrollHeight-10;
        }''')
        page.wait_for_timeout(1000)
        if bottom:
            page.wait_for_timeout(3000)
            if page.evaluate('''() => {const r=document.scrollingElement || document.documentElement; return r.scrollTop+window.innerHeight>=r.scrollHeight-10;}'''): break
    page.wait_for_timeout(5000)
    print('  Searching for resource links...',flush=True)

def links(page,resources=False):
    result=[]
    for frame in page.frames:
        try:
            result.extend(frame.evaluate('''(resources)=>{
              let all=[...document.querySelectorAll('a[href]')];
              if(resources){
                const hs=[...document.querySelectorAll('h1,h2,h3,h4,[role=heading]')];
                const h=hs.find(e=>/^(explore resources|additional resources(?: and related products)?|resources|downloads|related resources)$/i.test(e.textContent.trim()));
                if(!h)return [];
                const level=Number(h.tagName.slice(1))||2;
                const end=hs.find(e=>(h.compareDocumentPosition(e)&4)&&((Number(e.tagName.slice(1))||2)<=level));
                all=all.filter(a=>(h.compareDocumentPosition(a)&4)&&(!end||(a.compareDocumentPosition(end)&4)));
              }
              return all.map(a=>({url:a.href,text:(a.innerText||a.textContent||'').trim(),title:a.title||'',row:(a.closest('tr,li,article')?.innerText||'').slice(0,400)})).filter(a=>a.url);
            }''',resources))
        except Exception: pass
    return result

def scrape(context,name,url):
    folder=OUTPUT/clean(name)
    for cat in CATEGORIES: (folder/cat).mkdir(parents=True,exist_ok=True)
    hashes={hashlib.sha256(p.read_bytes()).hexdigest() for p in folder.rglob('*.pdf')}
    queue=deque([(url,None,0)]); seen=set(); page=context.new_page()
    try:
        while queue and len(seen)<MAX_PAGES:
            target,cat,depth=queue.popleft(); target=urldefrag(target)[0]
            if target in seen or not official(target) or depth>MAX_DEPTH: continue
            seen.add(target); print('  Opening:',target,flush=True)
            if cat and ('.pdf' in target.lower() or depth>0):
                data=fetch(context,target,page.url)
                if data is not None: save(data,folder,cat,name,hashes); continue
            try: load(page,target,product_page=depth==0)
            except Exception as e: print('  Page failed:',str(e)[:200]); continue
            if not official(page.url): continue
            items=links(page,resources=depth==0)
            if depth==0 and not items:
                for retry in range(3):
                    print(f'  Waiting for resources: retry {retry+1}/3',flush=True)
                    page.wait_for_timeout(5000)
                    page.evaluate('window.scrollTo(0,document.documentElement.scrollHeight)')
                    items=links(page,resources=True)
                    if items: break
            if depth==0 and not items:
                print('  Explore resources not found; see debug screenshot')
                debug=OUTPUT/'Debug'; debug.mkdir(exist_ok=True)
                page.screenshot(path=str(debug/(clean(name)+'.png')),full_page=True)
                (debug/(clean(name)+'.html')).write_text(page.content(),encoding='utf-8')
                print('  No resource links found at:',page.url,flush=True); continue
            # On a SiePortal entry, prefer explicitly English language links if current page is not English.
            for item in items:
                href=item['url']; label=item['text']+' '+item['title']; text=label.strip()
                if not official(href) or href in seen: continue
                if re.search(r'forum|configurator|commissioning tool|environmental|ecotech|software|firmware|certificate|online.catalog|technical support',text,re.I): continue
                detected=category(text)
                if depth==0:
                    if detected: queue.append((href,detected,1))
                    continue
                if re.fullmatch(r'english(?:\s*\(.*\))?',text,re.I) and cat:
                    queue.appendleft((href,cat,depth+1)); continue
                direct=('.pdf' in href.lower() or re.match(r'^(download|display)(\s*\(|\s*$)',text,re.I))
                if direct and (detected or cat):
                    data=fetch(context,href,page.url)
                    if data: save(data,folder,detected or cat,name,hashes)
                    elif re.match(r'^download',text,re.I):
                        try:
                            control=page.get_by_text(item['text'],exact=True).first
                            with page.expect_download(timeout=15000) as event: control.click(timeout=5000)
                            download=event.value; data=download.path().read_bytes(); save(data,folder,detected or cat,name,hashes)
                        except Exception as e: print('    Download not captured:',str(e)[:120])
                    continue
                if detected and depth<MAX_DEPTH and ('/view/' in href or '/entry/' in href or '/knowledge' in href or 'support.industry.siemens.com' in href or 'sieportal.siemens.com' in href):
                    queue.append((href,detected,depth+1))
            time.sleep(.5)
    finally: page.close()
    return [name]+[len(list((folder/c).glob('*.pdf'))) for c in CATEGORIES]

def main():
    OUTPUT.mkdir(exist_ok=True)
    items=products(); print('Siemens products found:',len(items))
    if TEST_LIMIT: items=items[:TEST_LIMIT]
    book=Workbook(); sheet=book.active; sheet.append(['Product',*CATEGORIES])
    with sync_playwright() as p:
        browser=p.chromium.launch(headless=HEADLESS)
        context=browser.new_context(accept_downloads=True,locale='en-US',viewport={'width':1440,'height':1000})
        for i,(name,url) in enumerate(items,1):
            print(f'\n[{i}/{len(items)}] {name}',flush=True)
            try: row=scrape(context,name,url)
            except Exception as e:
                print('Product error:',e); row=[name]+[len(list((OUTPUT/clean(name)/c).glob('*.pdf'))) for c in CATEGORIES]
            sheet.append(row); book.save(OUTPUT/'Siemens_Summary.xlsx')
        browser.close()
    print('Output:',OUTPUT.resolve())
if __name__=='__main__': main()
