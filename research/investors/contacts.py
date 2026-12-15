# One-off helper used to build top100_contacts.csv (see Read me sheet).
import json, csv, re, sys
S, OUT = sys.argv[1], sys.argv[2]
top = json.load(open(f"{S}/top100.json")); crawl = json.load(open(f"{S}/crawl.json"))
GENERIC = {"info","hello","contact","pitch","pitches","deals","dealflow","apply","team","founders","startups","submit","general","office","angel","community","operations","us-reception","mp-reception"}
SKIP = re.compile(r"^(press|media|careers|jobs|privacy|hr|lshr|lsadmin|admin|webmaster|noreply|no-reply|capacitybuilding)")
FORM = re.compile(r"pitch|apply|submit|contact|founder|get-in-touch|reach-us", re.I)
MANUAL = {  # official routes found by web search, Dec 2026
 "Reach Capital": ("https://reachcapital.com/apply", "", "Website moved to reachcapital.com. info@reachcapital.com appears only on third-party sites (unverified)."),
 "Owl Ventures": ("https://owlvc.com", "", "Pitches go through the form on owlvc.com; no published pitch email."),
 "Rethink Education": ("https://rethink-capital.com/contact", "", "Now part of Rethink Capital Partners; use the contact form."),
 "Ufi VocTech Trust (Ufi Ventures)": ("https://ufi.co.uk/ufi-ventures/pitch-to-us", "", "Ufi asks founders to use the form, not email; replies within 5 days. Initial cheques GBP 250K."),
 "SOSV": ("https://sosv.com/apply", "", "Application portal; contact@sosv.com appears only on third-party sites (unverified)."),
 "Soma Capital": ("https://somacap.com", "", "No published pitch email found."),
 "Unilazer Ventures (Ronnie Screwvala)": ("https://www.unilazer.com", "", "No public email; CB Insights lists Mumbai office phone 022 40983730."),
 "WGU Labs": ("https://wgulabs.org/accelerator/", "", "Apply via the accelerator page."),
 "Pekron Family Office": ("https://www.pekron.is", "", "Reykjavik family office; contact via website form."),
 "Learn Capital": ("https://learn.vc", "", "Website moved to learn.vc (not reachable from this environment)."),
 "Emerge Education": ("https://emergecapital.vc", "", "Website moved to emergecapital.vc (not reachable from this environment)."),
 "Educapital": ("https://educapitalvc.com", "", "Website moved to educapitalvc.com."),
}
BLOCKED = {"GSV Ventures","JFF Ventures","Orbit Ventures","Imaginable Futures","Omidyar Network","Edovate Capital"}
rows = []
for i, o in enumerate(top, 1):
    c = crawl.get(o["name"], {})
    em = {e: p for e, p in c.get("emails", {}).items() if not SKIP.match(e)}
    gen = [e for e in em if e.split("@")[0] in GENERIC]
    named = [e for e in em if e not in gen]
    form = next((p for p in c.get("pages", [])[1:] if FORM.search(p)), "")
    note = ""
    if o["name"] in MANUAL:
        form, _, note = MANUAL[o["name"]][0], 0, MANUAL[o["name"]][2]
    elif o["name"] in BLOCKED:
        note = "Website blocks automated reading; check it by hand."
    elif not c:
        note = "Website not reachable from this environment." if o["website"] else "No website on record; reach via LinkedIn or a warm intro."
    if len(named) > 5:
        note = (note + " " if note else "") + f"Firm publishes {len(named)} staff emails; first 5 shown."
    li = o["linkedin"] or next((u for u in c.get("linkedin_on_site", []) if "/company/" in u), "")
    li_src = "Shizune" if o["linkedin"] else ("Firm website" if li else "")
    src = sorted({em[e] for e in gen + named[:5]})
    rows.append({"Rank": i, "Name": o["name"], "Investor type": o["type"], "Fit score": o["score"],
                 "Website": MANUAL.get(o["name"], ("",))[0] if o["name"] in ("Learn Capital","Emerge Education","Educapital","Reach Capital") else o["website"],
                 "Pitch / contact page": form, "General email (published)": "; ".join(gen),
                 "Named emails (published by firm)": "; ".join(named[:5]), "Email found on": " ".join(src),
                 "LinkedIn": li, "LinkedIn source": li_src, "Twitter/X": o["twitter"], "Notes": note})
with open(OUT, "w", newline="", encoding="utf-8") as f:
    w = csv.DictWriter(f, fieldnames=list(rows[0])); w.writeheader(); w.writerows(rows)
print(sum(1 for r in rows if r["General email (published)"] or r["Named emails (published by firm)"]), "with email;",
      sum(1 for r in rows if r["Pitch / contact page"]), "with pitch/contact page;", sum(1 for r in rows if r["LinkedIn"]), "with LinkedIn")
