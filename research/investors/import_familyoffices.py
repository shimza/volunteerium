"""Turn saved familyofficelist.com sector pages into familyoffice_import.csv.

Usage: python3 -I research/investors/import_familyoffices.py <saved .html pages>
Keeps offices that invest directly (single-family offices, and multi-family
offices that say they make venture, early-stage, impact or direct investments).
Wealth managers whose listing only describes advisory services are dropped.
"""
import csv
import html
import os
import re
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, "familyoffice_import.csv")
META = re.compile(r"^(.+?) \| ((?:Single|Multi)[- ]family office)(?: \| Founded (\d{4}))?$", re.I)
NOT_VENTURE = re.compile(r"real estate investment firm|alternative credit|acquires|control transactions|"
                         r"commercial properties|small and mid-sized businesses|wealth management services", re.I)
INVESTS = re.compile(r"venture|early[- ]stage|startup|impact|direct invest|private (markets|companies)|seed", re.I)
THEME = re.compile(r"education|edtech|workforce|learning|skills", re.I)
DIRECT = re.compile(r"invests? (primarily )?(at the early|in growing)|originates and syndicates|direct investing arm|"
                    r"investing directly", re.I)
COUNTRY_FIX = {"KSA": "Saudi Arabia"}


def text_lines(raw):
    raw = re.sub(r"<(script|style)[^>]*>.*?</\1>", " ", raw, flags=re.S | re.I)
    raw = re.sub(r"<(br|p|div|li|h\d|tr|td|section|article)[^>]*>", "\n", raw, flags=re.I)
    txt = html.unescape(re.sub(r"<[^>]+>", " ", raw))
    return [re.sub(r"\s+", " ", l).strip() for l in txt.splitlines() if l.strip()]


def main(paths):
    rows = {}
    for path in paths:
        slug = os.path.basename(path)[:-5]
        L = text_lines(open(path, encoding="utf-8", errors="ignore").read())
        idx = [i for i, l in enumerate(L) if META.match(l)]
        for k, i in enumerate(idx):
            m = META.match(L[i])
            name, desc = L[i - 1], L[i + 1]
            single = m.group(2).lower().startswith("single")
            if NOT_VENTURE.search(desc) or (not single and not DIRECT.search(desc)):
                continue
            end = idx[k + 1] - 1 if k + 1 < len(idx) else min(i + 10, len(L))
            tags = [t for t in L[i + 2:end] if len(t) < 45 and not re.match(r".+\(\d+\)$", t)][:6]
            loc = m.group(1)
            parts = [p.strip() for p in loc.split(",")]
            country = parts[-1] if len(parts) > 1 and not re.fullmatch(r"[A-Z]{2}", parts[-1]) else "USA"
            country = COUNTRY_FIX.get(country.split()[-1], country) if "KSA" in country else country
            blob = desc + " " + " ".join(tags)
            score = 2 + bool(INVESTS.search(desc)) + bool(THEME.search(blob))
            rec = rows.setdefault(name, dict(
                name=name, type=m.group(2).capitalize(), city=", ".join(parts[:-1]) if country != "USA" else loc,
                country=country, desc=desc, tags=", ".join(tags), score=min(score, 4), lists=[]))
            rec["lists"].append(slug.replace("family-offices-investing-in-", ""))
    with open(OUT, "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=["name", "type", "city", "country", "desc", "tags", "score", "lists"])
        w.writeheader()
        for r in sorted(rows.values(), key=lambda r: (-r["score"], r["name"])):
            w.writerow(dict(r, lists=" ".join(sorted(set(r["lists"])))))
    print(f"{len(rows)} family offices -> {OUT}")


if __name__ == "__main__":
    main(sys.argv[1:])
