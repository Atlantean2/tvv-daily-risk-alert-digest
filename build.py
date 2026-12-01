"""Usage: python3 build.py [YYYY-MM-DD path/to/slate.docx]
With args: (re)render that issue into issues/DATE.html. Always regenerates index.html tabs from issues/*.html."""
import mammoth, os, re, html, sys, json, datetime, subprocess
sys.path.insert(0,'/workspace/risk-watcher'); from tvv_nav import nav, NAV_CSS, favicon_links, ensure_favicons, HOME_URL
T="TechVestVentures Daily Risk Alert Digest"
def render(D,src):
    imgdir=f"issues/img/{D}"; os.makedirs(imgdir,exist_ok=True); n=[0]
    # 2026-10-30 standing method: mirror Michael's docx graph widths (wp:extent cx / usable text width, cap 100%)
    # and apply any a:srcRect crop -- see /workspace/risk-watcher/docx_img_widths.py
    from docx_img_widths import pictures, crop_bytes
    import hashlib
    P=pictures(src); used=[False]*len(P)
    def img(i):
        n[0]+=1; ext=i.content_type.split("/")[-1]; fn=f"g{n[0]:02d}.{ext}"
        with i.open() as f: data=f.read()
        h=hashlib.md5(data).hexdigest(); k=n[0]-1
        if not (k<len(P) and not used[k] and P[k]["md5"]==h):   # fall back to first unused picture with same bytes
            k=next((j for j,q in enumerate(P) if not used[j] and q["md5"]==h),None)
        a={"src":f"img/{D}/{fn}","alt":f"Graph {n[0]}","loading":"lazy"}
        if k is not None:
            used[k]=True; q=P[k]
            if q["crop"]: data=crop_bytes(data,q["crop"])
            a["style"]=f"width:{q['pct']:g}%"
        else: print("WARN no width match for",fn)
        open(f"{imgdir}/{fn}","wb").write(data)
        return a
    b=mammoth.convert_to_html(open(src,"rb"),convert_image=mammoth.images.img_element(img)).value
    # reader-facing (Michael 10-30): readers never see "Slate" -- first line reads TVV RESEARCH DIGEST
    b=b.replace("TVV RESEARCH SLATE","TVV RESEARCH DIGEST").replace("Research Slate","Research Digest")
    # reader-facing: drop the internal star legend line
    b=re.sub(r'<p>(?:<[^>]+>)*\s*★\s*=\s*printed in today[^<]*(?:</[^>]+>)*</p>','',b)
    # 2026-11-03 (Michael pt176u): TVV Risk Center link. Merge "see all graphs click" + "TVV Risk Center" into one link,
    # and since mammoth drops Word headers, repeat the docx running-header line (when it carries the link) at the top.
    RC="https://atlantean2.github.io/tvv-daily-risk-alert-digest/"
    b=re.sub(r'<a href="'+re.escape(RC)+r'">\s*(?:<strong>)?\s*see all graphs click\s*(?:</strong>)?\s*</a>(\s*(?:</?strong>\s*)*)TVV Risk Center',
             lambda m: '<a class="risk-center" href="'+RC+'">see all graphs click TVV Risk Center</a>'+m.group(1).replace(' ',''),b)
    b=re.sub(r'<strong>\s*</strong>','',b)
    try:
        import zipfile
        z=zipfile.ZipFile(src); hx=[z.read(n).decode("utf8") for n in sorted(z.namelist()) if re.fullmatch(r"word/header\d+\.xml",n)]
        # 2026-11-11: Michael rewrote the running header link to "ALL RISK REPORTS click TVV Risk Center"
        def _plain(h): return re.sub(r"<[^>]+>","",h)
        hx=next((h for h in hx if "see all graphs click" in _plain(h) or "ALL RISK REPORTS click" in _plain(h)),None)
        if hx:
            paras=["".join(html.unescape(t) if t else " " for t in re.findall(r"<w:t(?: [^>]*)?>([^<]*)</w:t>|<w:tab/>",p)).strip() for p in re.findall(r"<w:p[ >].*?</w:p>",hx,flags=re.S)]
            paras=[re.sub(r"\s+"," ",p) for p in paras if p.strip()]
            blob=" ".join(paras)
            click="ALL RISK REPORTS click" if "ALL RISK REPORTS click" in blob else "see all graphs click"
            line=" — ".join(paras).replace(click,"").replace("TVV Risk Center","").strip()
            line=re.sub(r"\s*—\s*—\s*"," — ",line).strip(" —")
            b=f'<p class="rc-header">{html.escape(line)} &nbsp; <a class="risk-center" href="{RC}">{click} TVV Risk Center</a></p>'+b
    except Exception as e: print("WARN header",e)
    # 2026-11-12 (v3) / 2026-11-13: Prioritized Risk Summary — heading plus a two-column
    # table (red section label | text) in priority order, with no numbers.
    # Accepts the older "Action Alert Prioritized Risk Summary" title and "Sections"
    # / "Sections Ranking" headers, the Nov 14 "Prioritized Risk Summary" /
    # "Sections Ranked for Importance Today" form, the Nov 15 COMMODITY label
    # (METALS is kept for older issues), and the Nov 16 DERIVATIVES label.
    # "AI BOOST", "COMMODITY", and "DERIVATIVES" must precede shorter aliases.
    # 2026-11-17: Michael lengthened four labels (GEOPOLITICS, PREDICTIONS, TECHNOLOGY, INFRASTRUCT);
    # the old short forms stay as aliases so older Digests still parse.
    # 2026-11-16: Michael placed the summary both at the start and at the end;
    # convert every occurrence. Row paragraphs must begin with a label so the
    # opener cannot swallow later desks that merely mention AI, STOCKS, etc.
    # 2026-11-30 (Michael pt316u): Section 3 label is now NATURE RISK (quakes, volcano, solar) and
    # Section 4 is SPACE RISK; the two-word labels must precede SPACE. QUAKES stays for older issues.
    _SUM_LAB=r"ECONOMY|STOCKS|GEOPOLITICS|GEOPOL|TERROR|NATURE RISK|QUAKES|HEALTH|DERIVATIVES|COMMODITY|METALS|SPACE RISK|SPACE|INFRASTRUCT|INFRA|PREDICTIONS|ODDS|TECHNOLOGY|TECH|AI\s*[“\"]BOOST[”\"]|AI BOOST|AI"
    def _priority_html(m):
        heading=m.group(1).strip()
        date=m.group(2).strip()
        header=(m.group(3) or "Sections").strip()
        block=m.group(4)
        items=re.findall(
            r'<p>\s*(?:<span[^>]*>)*\s*(?:<strong>)?\s*(?:<span[^>]*>)*\s*('+_SUM_LAB+r')(?![A-Za-z])\s*(?:</span>)*\s*(?:</strong>)?\s*(?:</span>)*\s*(?:&nbsp;|\t| )*(.*?)</p>',
            block, flags=re.S)
        if not items:
            return m.group(0)
        rows="".join(f'<tr><th>{html.escape(lab)}</th><td>{t.strip()}</td></tr>' for lab,t in items)
        return (f'<h2 class="priority-summary">{html.escape(heading)} {html.escape(date)}</h2>'
                f'<table class="priority-summary"><thead><tr><th>{html.escape(header)}</th><th></th></tr></thead>'
                f'<tbody>{rows}</tbody></table>')
    _SUM_HDR=r"Sections(?: Ranking| Ranked for Importance Today)?"
    _BLANK_P=r"(?:\s*<p>\s*(?:<strong>)?\s*(?:&nbsp;|\s)*\s*(?:</strong>)?\s*</p>)*"
    b=re.sub(
        r'<p>(?:<strong>)?\s*((?:Action Alert )?Prioritized (?:Risk )?Summary)\s+([^<]+?)(?:</strong>)?\s*</p>'
        +_BLANK_P+
        r'(?:\s*<p>\s*(?:<strong>)?\s*('+_SUM_HDR+r')\s*(?:</strong>)?\s*</p>)?'
        +_BLANK_P+
        r'((?:\s*<p>\s*(?:<span[^>]*>)*\s*(?:<strong>)?\s*(?:<span[^>]*>)*\s*(?:'+_SUM_LAB+r')(?![A-Za-z]).*?</p>)+)',
        _priority_html, b, flags=re.S)
    b=re.sub(r'<a href="(https?://[^"]+)"',r'<a href="\1" target="_blank" rel="noopener"',b)
    # desk headings -> h2
    b=re.sub(r'<p><strong>(\d{2} [A-Z][A-Z &/-]*|\d{1,2}\. [^<]{3,80})</strong></p>',r'<h2 class="desk">\1</h2>',b)
    # desk headings typed as Word headings -> same h2
    b=re.sub(r'<h[1-3]>(?:<strong>)?(\d{1,2}\. [^<]{3,80})(?:</strong>)?</h[1-3]>',r'<h2 class="desk">\1</h2>',b)
    # ACTION-ALERT block (through the paragraph before Graph Sources) -> red-bordered box
    b=re.sub(r'(<p>(?:(?!<p>).)*?ACTION-ALERT.*?)(?=<p><strong>Graph Sources|$)',r'<div class="action-box">\1</div>',b,count=1,flags=re.S)
    # ● paragraphs -> list items, grouped into <ul>
    b=re.sub(r'<p>\s*●\s*(.*?)</p>',r'<li>\1</li>',b,flags=re.S)
    b=re.sub(r'((?:<li>.*?</li>)+)',r'<ul class="items">\1</ul>',b,flags=re.S)
    page=f'''<!doctype html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>{T} — {D}</title>{favicon_links("../assets/")}<link rel="stylesheet" href="../assets/style.css"><script>if(!/[?&]raw/.test(location.search))location.replace("../index.html#{D}")</script></head><body><main id="issue">{b}</main></body></html>'''
    open(f"issues/{D}.html","w").write(page); print(D,n[0],"images")
CSS="""body{margin:0;font:16px/1.5 Arial,Helvetica,sans-serif;color:#111;background:#fafafa}
#top{position:sticky;top:0;z-index:9;background:#fff;box-shadow:0 2px 6px #0002}
header{border-bottom:3px solid #e8063c;display:flex;align-items:center;gap:14px;padding:8px 16px}
header img{height:56px}header h1{font-size:1.25rem;margin:0}
header a.tvv-home{display:flex;align-items:center;flex:0 0 auto;line-height:0;text-decoration:none;cursor:pointer}
header a.tvv-home:hover,header a.tvv-home:focus{opacity:.85}
header a.tvv-home:focus-visible{outline:2px solid #e8063c;outline-offset:2px}
#tabs{display:flex;gap:6px;overflow-x:auto;white-space:nowrap;padding:6px 12px;background:#f3f3f3;border-bottom:1px solid #ddd;-webkit-overflow-scrolling:touch}
#tabs button{flex:0 0 auto;font:600 14px Arial,sans-serif;padding:6px 12px;border:1px solid #bbb;border-radius:16px;background:#fff;color:#222;cursor:pointer}
#tabs button[aria-selected=true]{background:#e8063c;border-color:#e8063c;color:#fff}
main{max-width:1040px;margin:0 auto;padding:16px;background:#fff}
main img{width:100%;max-width:1000px;height:auto;display:block;margin:14px auto}
a{color:#0645ad;text-decoration:underline}h2{border-top:2px solid #e8063c;padding-top:8px;margin-top:22px;font-size:1.2rem;font-weight:700;scroll-margin-top:130px}
h2.priority-summary{border-top:2px solid #C9A227;text-align:left;font-size:1.25rem;margin:28px 0 0;color:#EE0000}
table.priority-summary{width:100%;border-collapse:collapse;margin:2px 0 20px;font-size:10.5pt}
table.priority-summary th,table.priority-summary td{vertical-align:top;padding:2px 10px 2px 0;text-align:left;font-weight:400}
table.priority-summary thead th{font-weight:700;color:#111}
table.priority-summary tbody th{font-weight:700;color:#B91C1C;white-space:nowrap;width:1.35in}
main table{width:100%;border-collapse:collapse}main td{display:block;width:100%;padding:0}main td:empty{display:none}
ul.items{margin-left:24px;padding-left:1.1em}
.action-box{border:3px solid #e8063c;padding:10px 14px;margin:20px 0}a.risk-center{font-weight:700;color:#C00000}.rc-header{font-size:.9rem;color:#1a1a1a;border-bottom:2px solid #C9A227;padding-bottom:6px;margin:0 0 12px}ul.items li{margin:6px 0}
@media(max-width:600px){header img{height:40px}header h1{font-size:1rem}}"""
if len(sys.argv)==3: render(sys.argv[1],sys.argv[2])
open("assets/style.css","w").write(CSS+NAV_CSS)
issues=sorted([f[:-5] for f in os.listdir("issues") if re.fullmatch(r"\d{4}-\d{2}-\d{2}\.html",f)],reverse=True)
lab={d:datetime.date.fromisoformat(d).strftime("%a %b %-d, %Y") for d in issues}
# 2026-11-13: X preview card (2400x1350 v2). Generate 7 rows, no footer URL,
# from the newest issue's mh docx via gate/make_x_card.py, then emit og:/twitter:
# tags on index.html so a link posted on X shows a clickable image.
SITE_URL="https://atlantean2.github.io/tvv-daily-risk-alert-digest/"
XCARD_MAX=4*1024*1024
def optimize_x_card(path):
    if not os.path.isfile(path) or os.path.getsize(path)<=XCARD_MAX: return
    for cmd in (["optipng","-o7","-quiet",path],["zopflipng","-y",path,path]):
        try:
            if subprocess.call(["which",cmd[0]],stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL)==0:
                subprocess.check_call(cmd)
                if os.path.getsize(path)<=XCARD_MAX: return
        except Exception as e: print("WARN x-card lossless",cmd[0],e)
    if os.path.getsize(path)<=XCARD_MAX: return
    try:
        from PIL import Image
        im=Image.open(path)
        tmp=path+".tmp.png"
        # lossless recompress first
        im.save(tmp, format="PNG", optimize=True, compress_level=9)
        if os.path.getsize(tmp)<os.path.getsize(path):
            os.replace(tmp,path)
        elif os.path.isfile(tmp): os.remove(tmp)
        if os.path.getsize(path)<=XCARD_MAX: return
        # careful adaptive palette only if still over 4 MB
        q=im.convert("P", palette=Image.ADAPTIVE, colors=256)
        q.save(tmp, format="PNG", optimize=True, compress_level=9)
        if os.path.getsize(tmp)<=XCARD_MAX or os.path.getsize(tmp)<os.path.getsize(path):
            os.replace(tmp,path)
        elif os.path.isfile(tmp): os.remove(tmp)
    except Exception as e: print("WARN x-card optimize",e)
    if os.path.getsize(path)>XCARD_MAX: print("WARN x-card still over 4 MB:",os.path.getsize(path))
def ensure_x_card(d):
    dest=f"issues/img/{d}/x-card.png"
    src=os.path.join("..","issues",d,f"TVV X Card {d}.png")
    docx=os.path.join("..","issues",d,f"TVV Digest {d} mh.docx")
    maker=os.path.join("..","gate","make_x_card.py")
    if os.path.isfile(docx) and os.path.isfile(maker):
        subprocess.check_call([sys.executable,os.path.abspath(maker),"--date",d,"--docx",os.path.abspath(docx),"--rows","7","--out",os.path.abspath(src)])
        optimize_x_card(src)
    if os.path.isfile(src):
        os.makedirs(f"issues/img/{d}",exist_ok=True)
        open(dest,"wb").write(open(src,"rb").read())
        return dest
    if os.path.isfile(dest): return dest
    return None
def og_meta(latest):
    if not latest: return ""
    card=ensure_x_card(latest)
    if not card: return ""
    url=SITE_URL+card
    issue_html=open(f"issues/{latest}.html",encoding="utf-8").read() if os.path.isfile(f"issues/{latest}.html") else ""
    blocks=re.findall(r'<table class="priority-summary">.*?<tbody>(.*?)</tbody>',issue_html,flags=re.S)
    parts=[]
    if blocks:
        for lab_,t in re.findall(r'<tr><th>([^<]+)</th><td>(.*?)</td></tr>',blocks[0]):
            t=html.unescape(re.sub(r'<[^>]+>','',t)).strip()
            parts.append(f"{lab_}: {t}")
    desc=" ".join(parts[:3]) if parts else f"TVV Daily Risk Alert Digest for {datetime.date.fromisoformat(latest).strftime('%B %-d, %Y')}."
    if len(desc)>240 and len(parts)>=2:
        desc=" ".join(parts[:2])
    h2=re.search(r'<h2 class="priority-summary">([^<]+)</h2>', issue_html)
    if h2 and "Action Alert Prioritized Risk Summary" in h2.group(1):
        title_base="Action Alert Prioritized Risk Summary"
    elif h2 and "Prioritized Risk Summary" in h2.group(1):
        title_base="Prioritized Risk Summary"
    else:
        title_base="Prioritized Risk Summary"
    title=f"{title_base} — {datetime.date.fromisoformat(latest).strftime('%b %-d, %Y')}"
    e=lambda s: html.escape(s, quote=True)
    return (f'<meta property="og:title" content="{e(title)}">'
            f'<meta property="og:description" content="{e(desc)}">'
            f'<meta property="og:image" content="{e(url)}">'
            f'<meta property="og:image:width" content="2400">'
            f'<meta property="og:image:height" content="1350">'
            f'<meta property="og:url" content="{e(SITE_URL)}">'
            f'<meta property="og:type" content="website">'
            f'<meta name="twitter:card" content="summary_large_image">'
            f'<meta name="twitter:title" content="{e(title)}">'
            f'<meta name="twitter:description" content="{e(desc)}">'
            f'<meta name="twitter:image" content="{e(url)}">')
og=og_meta(issues[0] if issues else None)
tabs="".join(f'<button role="tab" data-d="{d}" aria-selected="false">{lab[d]}</button>' for d in issues)
JS="""const tabs=[...document.querySelectorAll('#tabs button')],m=document.getElementById('content'),ds=tabs.map(t=>t.dataset.d);
async function show(d){if(!ds.includes(d))d=ds[0];tabs.forEach(t=>t.setAttribute('aria-selected',t.dataset.d==d));
document.querySelector(`#tabs [data-d="${d}"]`).scrollIntoView({inline:'nearest',block:'nearest'});
m.innerHTML='<p>Loading…</p>';try{const r=await fetch('issues/'+d+'.html',{cache:'no-cache'});const doc=new DOMParser().parseFromString(await r.text(),'text/html');
const c=doc.querySelector('#issue');c.querySelectorAll('img').forEach(i=>i.setAttribute('src','issues/'+i.getAttribute('src')));
c.querySelectorAll('a[href^="http"]').forEach(a=>{a.target='_blank';a.rel='noopener'});m.innerHTML=c.innerHTML;document.title=TT+' — '+d;window.scrollTo(0,0)}
catch(e){m.innerHTML='<p>Could not load issue '+d+'.</p>'}}
const TT=document.title;tabs.forEach(t=>t.onclick=()=>{location.hash=t.dataset.d});
addEventListener('hashchange',()=>show(location.hash.slice(1)));show(location.hash.slice(1));"""
idx=f'''<!doctype html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>{T}</title>{og}{favicon_links("assets/")}<link rel="stylesheet" href="assets/style.css"></head><body>{nav("digest")}<div id="top"><header><a class="tvv-home" href="{HOME_URL}" aria-label="TechVestVentures home"><img src="assets/logo.png" alt="TVV logo"></a><h1>{T}</h1></header><nav id="tabs" role="tablist" aria-label="Issue dates">{tabs}</nav></div><main id="content"></main><script>{JS}</script></body></html>'''
ensure_favicons("assets"); open("index.html","w").write(idx); open(".nojekyll","w").write(""); print("tabs:",issues)
