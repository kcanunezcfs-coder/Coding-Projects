import re
import hashlib
from pathlib import Path
from urllib.parse import urljoin, urlparse
import pandas as pd
from playwright.sync_api import sync_playwright

BASE_DIR = Path(__file__).resolve().parent
EXCEL_FILE = BASE_DIR / "Asset Product List(3).xlsx"
OUTPUT = BASE_DIR / "Lenze"
HEADLESS = False
TIMEOUT = 60000
CATEGORIES = ["Datasheet", "Manual", "Brochure", "Catalogue"]
SECTIONS = ["Project planning", "Commissioning and operation",
            "Market approvals and environment", "General information"]

def safe(s):
    return re.sub(r'[<>:"/\\|?*]', "_", str(s)).strip().rstrip(".")

def category(s):
    s = s.strip().lower()
    if re.fullmatch(r"data\s*sheets?", s): return "Datasheet"
    if re.fullmatch(r"brochures?", s): return "Brochure"
    if re.fullmatch(r"catalog(?:ue)?s?", s): return "Catalogue"
    if re.fullmatch(r"(?:user |operating |installation |hardware |software )?manuals?|operating instructions|installation instructions|mounting instructions|commissioning instructions|project planning", s): return "Manual"
    return None

# Find the smallest support container that contains the heading
# and at least one of the document accordion labels.
SCOPE = """heading => {
 let p = heading.parentElement;
 while(p && p !== document.body) {
   if (/Commissioning and operation|Market approvals and environment|General information/i.test(p.innerText))
     {p.setAttribute('data-scraper-support','yes'); return true;}
   p=p.parentElement;
 }
 return false;
}"""

# Traverse visible elements in DOM order, tracking the latest
# document-type heading. Only exact EN controls are collected.
COLLECT = """root => {
 const out=[]; let current=''; let n=0;
 const visible=e=>!!(e.getClientRects().length && getComputedStyle(e).visibility!=='hidden');
 const type=/^(?:data\\s*sheets?|brochures?|catalog(?:ue)?s?|(?:user |operating |installation |hardware |software )?manuals?|operating instructions|installation instructions|mounting instructions|commissioning instructions|project planning)$/i;
 const section=/^(?:Project planning|Commissioning and operation|Market approvals and environment|General information)$/i;
 for(const e of root.querySelectorAll('*')){
   if(!visible(e)) continue;
   const t=(e.innerText||'').trim().replace(/\\s+/g,' ');
   const leaf=!Array.from(e.children).some(c=> (c.innerText||'').trim()===t);
   if(leaf && section.test(t)) current='';
   if(leaf && type.test(t)) current=t;
   if(!e.matches('a,button,[role=button]') || t!=='EN') continue;
   const id=e.getAttribute('data-scraper-en') || ('en-'+(window.__lenzeCounter=(window.__lenzeCounter||0)+1));
   e.setAttribute('data-scraper-en',id);
   out.push({id, category:current, href:e.getAttribute('href')||'', title:e.getAttribute('title')||''});
 }
 return out;
}"""

def official(url):
    host = urlparse(url).hostname or ""
    return host == "lenze.com" or host.endswith(".lenze.com")

def save(data, headers, folder, product, cat, hashes):
    mime = headers.get("content-type","").lower()
    if b"%PDF-" in data[:1024]: ext=".pdf"
    elif "wordprocessingml" in mime: ext=".docx"
    elif "msword" in mime: ext=".doc"
    elif "spreadsheetml" in mime: ext=".xlsx"
    elif "text/html" in mime: ext=".html"
    else: return False
    digest=hashlib.sha256(data).hexdigest()
    if digest in hashes: return True
    i=1
    while (folder/cat/f"{safe(product)}_{cat} {i}{ext}").exists(): i+=1
    path=folder/cat/f"{safe(product)}_{cat} {i}{ext}"
    path.write_bytes(data)
    hashes.add(digest)
    print("    Saved:",path.name,flush=True)
    return True

def scrape(context, product, url):
    folder=OUTPUT/safe(product)
    for cat in CATEGORIES: (folder/cat).mkdir(parents=True,exist_ok=True)
    hashes={hashlib.sha256(p.read_bytes()).hexdigest() for p in folder.rglob("*") if p.is_file()}
    seen=set()
    page=context.new_page()
    if product.strip().lower() == "i650 motec":
        url = "https://www.lenze.com/en-de/products/inverters/frequency-inverters/i650-motec-frequency-inverter"
    try:
        print("  Opening:", url, flush=True)
        page.goto(url,wait_until="domcontentloaded",timeout=TIMEOUT)
        for label in ["Accept all","Accept all cookies","Allow all"]:
            try:
                b=page.get_by_role("button",name=label,exact=True).first
                if b.is_visible(): b.click(timeout=2000)
            except Exception: pass
        print("  Loaded:", page.url, flush=True)
        root = None
        # Scroll gradually to trigger lazy-loaded documentation.
        for attempt in range(16):
            for frame in page.frames:
                headings = frame.get_by_text(re.compile(r"^\s*Product\s+support\s*$", re.I))
                for i in range(headings.count()):
                    h = headings.nth(i)
                    if not h.is_visible():
                        continue
                    h.scroll_into_view_if_needed(timeout=5000)
                    if h.evaluate(SCOPE):
                        root = frame.locator('[data-scraper-support="yes"]')
                        break
                if root is not None:
                    break
            if root is not None:
                break
            page.evaluate("window.scrollBy(0, Math.max(500, window.innerHeight * 0.8))")
            page.wait_for_timeout(1000)
        if root is None:
            raise RuntimeError("Product support or document sections not detected; check debug screenshot and loaded URL")
        print("  Product support located", flush=True)
        def download_control(item, cat):
            control = root.locator('[data-scraper-en="' + item["id"] + '"]')
            preview = page
            original_pages = set(context.pages)
            try:
                control.scroll_into_view_if_needed()
                control.click(timeout=10000)
                # A preview may appear as a modal or as a new tab.
                for _ in range(40):
                    new_pages = [p for p in context.pages if p not in original_pages]
                    if new_pages:
                        preview = new_pages[-1]
                    choices = preview.locator('button, a, [role="button"], input[type="submit"]').filter(has_text=re.compile(r"^\s*Download\s*$", re.I))
                    visible = [choices.nth(i) for i in range(choices.count()) if choices.nth(i).is_visible()]
                    if visible:
                        button = visible[-1]
                        break
                    preview.wait_for_timeout(500)
                else:
                    raise RuntimeError("Download button not found in preview")
                with preview.expect_download(timeout=TIMEOUT) as event:
                    button.click(timeout=10000)
                download = event.value
                data = download.path().read_bytes()
                name = download.suggested_filename.lower()
                mime = {".doc": "application/msword", ".docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document", ".xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", ".html": "text/html", ".htm": "text/html"}.get(Path(name).suffix, "")
                if not save(data, {"content-type": mime}, folder, product, cat, hashes):
                    print("    Unsupported downloaded file:", name, flush=True)
            finally:
                if preview is not page:
                    if not preview.is_closed(): preview.close()
                else:
                    # Cancel closes the preview without changing the support section.
                    cancel = page.get_by_text("Cancel", exact=True).last
                    try:
                        if cancel.is_visible(): cancel.click(timeout=5000)
                    except Exception:
                        page.keyboard.press("Escape")
                    page.wait_for_timeout(300)

        def collect():
            for item in root.evaluate(COLLECT):
                cat = category(item["category"])
                if not cat or item["id"] in seen: continue
                seen.add(item["id"])
                try:
                    print("    Clicking EN:", cat, item["id"], flush=True)
                    download_control(item, cat)
                except Exception as exc:
                    print("    Download failed:", cat, item["id"], exc, flush=True)
        collect()
        for section in SECTIONS:
            try:
                target=root.get_by_text(re.compile(r"^"+re.escape(section)+r"\s*\+?$",re.I)).first
                if not target.is_visible(): continue
                target.scroll_into_view_if_needed()
                # Click the accordion header (same toggle as the blue +).
                target.click(timeout=5000)
                page.wait_for_timeout(1000)
                print("  Section:",section,flush=True)
                collect()
            except Exception as exc: print("  Section unavailable:",section,exc)
    except Exception as exc:
        print("  Product error:",exc,flush=True)
        debug = OUTPUT / "Debug"
        debug.mkdir(exist_ok=True)
        try:
            page.screenshot(path=str(debug / (safe(product) + ".png")), full_page=True)
            (debug / (safe(product) + ".html")).write_text(page.content(), encoding="utf-8")
        except Exception as debug_error:
            print("  Debug capture failed:", debug_error, flush=True)
    finally: page.close()
    return {"Product":product,**{cat:sum(p.is_file() for p in (folder/cat).iterdir()) for cat in CATEGORIES}}

def main():
    df=pd.read_excel(EXCEL_FILE)
    df.columns=df.columns.str.strip()
    df=df[df["Competitor"].astype(str).str.strip().str.lower()=="lenze"]
    df=df.dropna(subset=["Product Name","Link"]).drop_duplicates(subset=["Product Name","Link"])
    OUTPUT.mkdir(exist_ok=True)
    results=[]
    with sync_playwright() as p:
        browser=p.chromium.launch(headless=HEADLESS)
        context=browser.new_context(locale="en-US",accept_downloads=True)
        for i,(_,row) in enumerate(df.iterrows(),1):
            name=str(row["Product Name"])
            if isinstance(row["Product Name"],float) and row["Product Name"].is_integer(): name=str(int(row["Product Name"]))
            print(f"\n[{i}/{len(df)}] {name}",flush=True)
            results.append(scrape(context,name,str(row["Link"]).strip()))
            pd.DataFrame(results).to_excel(OUTPUT/"Lenze_Summary.xlsx",index=False)
        browser.close()
    print("Finished:",OUTPUT.resolve())

if __name__=="__main__":
    main()
