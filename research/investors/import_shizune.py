"""Turn saved Shizune list pages into shizune_import.csv.

Usage: python3 -I research/investors/import_shizune.py <dir with saved .html pages>
Each page embeds its investor list as JSON-LD (schema.org ItemList); only that
public, organisation/person-level data is kept (no emails or phone numbers).
"""
import csv
import json
import os
import re
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, "shizune_import.csv")
FIELDS = ["name", "kind", "city", "country", "url", "linkedin", "twitter", "deals", "recent_deals",
          "stages", "typical_round", "tags", "lists", "source"]

LD = re.compile(r'<script[^>]*application/ld\+json[^>]*>(.*?)</script>', re.S)
DESC = re.compile(r"(\d+) investments in (.+?) startups(?:, (\d+) in the past 12 months)?\.")
STAGE = re.compile(r"Stage focus: ([^.]+)\.")
ROUND = re.compile(r"Typical round ([^.]+(?:\.\d+[^.]*)?)\.")
NON_TOPIC = {"Seed", "Pre-Seed", "Series A", "Series B", "Series C", "Angel", "Grant",
             "Convertible Note", "Debt Financing", "Venture - Series Unknown",
             "Non-Equity Assistance", "Private Equity", "Secondary Market"}


def items(doc):
    stack = [doc]
    while stack:
        x = stack.pop()
        if isinstance(x, list):
            stack.extend(x)
        elif isinstance(x, dict):
            if x.get("@type") == "ItemList":
                for it in x.get("itemListElement", []):
                    o = it.get("item") or {}
                    if o.get("@type") in ("Organization", "Person") and o.get("name"):
                        yield o
            stack.extend(v for v in x.values() if isinstance(v, (dict, list)))


def main(src_dir):
    found = {}
    for fn in sorted(os.listdir(src_dir)):
        if not fn.endswith(".html"):
            continue
        slug = fn[:-5]
        html = open(os.path.join(src_dir, fn), encoding="utf-8", errors="ignore").read()
        for m in LD.finditer(html):
            try:
                doc = json.loads(m.group(1))
            except ValueError:
                continue
            for o in items(doc):
                desc = o.get("description", "")
                d = DESC.search(desc)
                deals = int(d.group(1)) if d else 0
                recent = int(d.group(3)) if d and d.group(3) else 0
                st = STAGE.search(desc)
                rd = ROUND.search(desc)
                addr = o.get("address") or {}
                tags = [t for t in o.get("knowsAbout", []) if t not in NON_TOPIC]
                rec = found.get(o["name"])
                if rec is None:
                    rec = found[o["name"]] = dict(
                        name=o["name"], kind=o["@type"], city=addr.get("addressLocality", ""),
                        country=addr.get("addressCountry", ""), url=o.get("url", ""),
                        linkedin=next((u for u in o.get("sameAs", []) if "linkedin.com" in u), ""),
                        twitter=next((u for u in o.get("sameAs", []) if "twitter.com" in u or "x.com" in u), ""),
                        deals=0, recent_deals=0, stages=st.group(1) if st else "",
                        typical_round=rd.group(1).replace("–", "-") if rd else "",
                        tags=", ".join(tags[:6]), lists=[], source="")
                rec["lists"].append(slug)
                if deals > rec["deals"]:
                    rec["deals"], rec["source"] = deals, f"https://shizune.co/investors/{slug}"
                rec["recent_deals"] = max(rec["recent_deals"], recent)
                if not rec["source"]:
                    rec["source"] = f"https://shizune.co/investors/{slug}"
    with open(OUT, "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=FIELDS)
        w.writeheader()
        for rec in sorted(found.values(), key=lambda r: (-r["deals"], r["name"])):
            rec = dict(rec, lists=" ".join(sorted(set(rec["lists"]))))
            w.writerow(rec)
    print(f"{len(found)} investors from {src_dir} -> {OUT}")


if __name__ == "__main__":
    main(sys.argv[1])
