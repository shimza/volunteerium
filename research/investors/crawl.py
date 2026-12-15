# One-off helper used to build top100_contacts.csv (see Read me sheet).
import json, re, sys, subprocess, urllib.parse, html as H
S = sys.argv[1]
top = json.load(open(f"{S}/top100.json"))
allowed = set(sys.argv[2].split(","))
EMAIL = re.compile(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}")
KEY = re.compile(r"contact|pitch|apply|submit|founder|reach-us|get-in-touch|about|team|people", re.I)
def get(u):
    try:
        return subprocess.run(["curl", "-sSL", "-m", "20", "-A", "Mozilla/5.0", u], capture_output=True, text=True, errors="ignore").stdout
    except Exception:
        return ""
res = {}
for o in top:
    w = o["website"]
    if not w: continue
    host = urllib.parse.urlparse(w).netloc.lower()
    if host not in allowed: continue
    root = host[4:] if host.startswith("www.") else host
    dom = ".".join(root.split(".")[-2:]) if not root.endswith((".co.uk", ".com.br", ".com.cn")) else ".".join(root.split(".")[-3:])
    w = "https://" + host + urllib.parse.urlparse(w).path
    pages, emails, lis, seen = [w], {}, set(), set()
    home = get(w)
    for href in re.findall(r'href="([^"#]+)"', home):
        u = urllib.parse.urljoin(w, H.unescape(href))
        p = urllib.parse.urlparse(u)
        if p.netloc.lower().endswith(root) and KEY.search(p.path) and u not in pages and len(pages) < 6:
            pages.append(u)
    for i, u in enumerate(pages):
        t = home if i == 0 else get(u)
        if not t: continue
        for e in set(EMAIL.findall(H.unescape(t.replace("%40", "@")))):
            e = e.strip(".").lower()
            if e.endswith(dom) and not re.search(r"\.(png|jpg|jpeg|gif|svg|webp)$", e):
                emails.setdefault(e, u)
        lis.update(m for m in re.findall(r'https?://(?:www\.)?linkedin\.com/(?:company|in)/[A-Za-z0-9_\-%.]+/?', t))
    res[o["name"]] = {"emails": emails, "linkedin_on_site": sorted(lis)[:3], "pages": pages}
    print(o["name"], "|", ", ".join(emails) or "-", flush=True)
json.dump(res, open(f"{S}/crawl.json", "w"), indent=1)
