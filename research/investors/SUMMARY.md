# Investor research: lifelong learning & skill progression

Summary of a research session (Dec 2026), to start a new chat from.
All files are in `research/investors/` on branch `ccr-06e99066-3v9jjc` of `shimza/volunteerium`.

## Goal

Build a list of family offices, angel investors and early-round (pre-seed/seed) investors likely to back
next-generation lifelong learning and skill-progression startups.

## What exists

| File | What it is |
|---|---|
| `lifelong_learning_investors.xlsx` | Main workbook. Sheets: **Top 100 contacts**, **Investors** (5,733 rows plus yellow outreach-tracker columns), **Check sizes**, Summary, Read me, Grants & competitions |
| `lifelong_learning_investors.csv` | The Investors sheet as CSV |
| `top100_contacts.csv` | The Top 100 contacts sheet as CSV |
| `shizune_import.csv` | Raw investor data parsed from shizune.co |
| `familyoffice_import.csv` | Family offices parsed from familyofficelist.com (direct investors only) |
| `build_investor_list.py` | Builds the workbook and CSV from the curated rows plus `shizune_import.csv` and `top100_contacts.csv` |
| `import_shizune.py` | Turns saved Shizune pages into `shizune_import.csv` |
| `import_familyoffices.py` | Turns saved familyofficelist.com pages into `familyoffice_import.csv` |
| `crawl.py`, `contacts.py` | One-off helpers used to collect the top-100 contact details |

**5,733 investors**, each with a **fit score from 1 to 5**, a **check size tier** and an **"easy yes"** line
saying what they sign fastest:

| Score | Count | Meaning |
|---|---|---|
| 5 | 29 | Thesis is learning/skills/workforce and active at seed |
| 4 | 108 | Strong recent learning deal or adjacent thesis |
| 3 | 609 | Generalist with education deals, a very active impact investor, or an angel network |
| 2 | 4,987 | Has backed education or impact companies; lower odds |

The ~750 rows scored 3 to 5 are the real target list. The mix is 2,231 named angels, 121 family offices,
and the rest funds, corporates, foundations and accelerators. By region: Europe 1,983, North America 1,196,
Asia 868, Middle East 236, Latin America 205, Oceania 186, Africa 132; 908 have no country.

## Check sizes

| Tier | Amount | Who writes it | What they need to see | Count |
|---|---|---|---|---|
| Small | $5K–$100K | Angels, angel-group members, crowdfunding, accelerators | A believable founder and, ideally, a lead already in | 2,245 |
| Medium | $100K–$1M | Pre-seed/seed funds, micro-VCs, syndicates, family offices' direct deals, grants | A live product with early users, pilots or first revenue | 1,283 |
| Big | $1M+ (seed lead $1–5M, Series A $5–20M) | Specialist VCs leading rounds, multi-stage funds, corporates | Real revenue (often $1M+ a year by Series A) or hard outcome data | 867 |

1,297 investors span Medium–Big and 41 span Small–Medium. A pre-seed round ($250K–$1.5M) usually fills with one
Medium lead plus 5–20 Small cheques; a seed round ($1.5M–$5M) with one Big lead plus a few Medium cheques.
Tiers come from a stated cheque size where there is one, otherwise from investor type and stage focus. The "easy
yes" line is hand-written for ~30 key targets and generated for the rest: a guide to the pitch that fits, not a
promise they will invest.

## Where the data came from

- **Hand-curated (132):** web searches plus public record. 39 are confirmed by a 2025–26 deal or fund close.
- **shizune.co (~5,400 after filtering):** 776 edtech, education, recruiting, impact and social-impact lists, with
  angel lists by country, and each investor's education and impact deal counts. Impact-only investors in unrelated
  fields (energy, manufacturing, biotech) are left out. Scores come from deal count (40+ = 4, 10+ = 3, else 2) plus 1 if 5+ deals
  in the last 12 months.
- **familyofficelist.com (121 family offices):** the education, technology, venture-capital and impact lists. Only
  offices that invest directly are kept; wealth managers that just mention venture as an asset class are left out.
- **ellty.com, pitchkit.net, a Substack edtech seed map (~47):** these write-ups can be auto-generated, so
  check each one before outreach.
- **vcsheet.com:** blocked by a bot check; nothing came from there.

## Highest-priority targets and how to reach them

| Investor | Type | Route |
|---|---|---|
| Reach Capital | Edtech VC; $265M Fund V (Aug 2026) | Form: reachcapital.com/apply |
| Learn Capital | Edtech VC | learn.vc (site moved) |
| GSV Ventures | Edtech VC, "Pre-K to Gray" | LinkedIn; site blocks bots |
| Owl Ventures | Edtech VC | Form on owlvc.com |
| Emerge Education | Pre-seed/seed, human capital, London | emergecapital.vc (site moved) |
| Brighteye Ventures | Fund III $72M (Sep 2026), "HumanOS" | info@brighteyevc.com |
| Educapital | Edtech/future of work, Paris | educapitalvc.com (site moved) |
| Jean Hammond / LearnLaunch | Angel + accelerator, Boston | info@learnlaunch.org |
| Emerson Collective | Family office (Laurene Powell Jobs) | info@emersoncollective.com |
| Nexus & Panthera Family Offices | Backed AcademyAI (workplace AI skills) pre-seed, 2026 | No website; LinkedIn or warm intro |
| JFF Ventures | Workforce pre-seed/seed | LinkedIn; site blocks bots |
| Rethink Education | Edtech VC, raising Fund IV | Form: rethink-capital.com/contact |
| New Markets Venture Partners | Edtech/workforce VC | newmarketsvp.com/contact-us |
| Ufi Ventures | UK vocational/adult skills; GBP 250K first cheques | Form only: ufi.co.uk/ufi-ventures/pitch-to-us |
| Kapor Capital | Impact VC | kaporcapital.com/pitch |
| Unilazer Ventures | Family office of Ronnie Screwvala (upGrad) | unilazer.com; Mumbai office phone 022 40983730 |
| Lumina, Strada, Imaginable Futures | Foundations/impact investors in post-school learning | See the Top 100 contacts sheet |

**Grants and competitions** (equity-free money and investor exposure) are in their own sheet: IES SBIR grants
(up to $1M), NewSchools grants ($150K–$250K), the Jacobs Foundation LEIF programme, GSV Cup, EdTech Week
Shark Tank (up to $250K), GESAwards, SXSW EDU Launch and LearnLaunch.

## Contact details for the top 100

| What | Found for | Rule used |
|---|---|---|
| LinkedIn | 81 | From Shizune or the firm's own website |
| Pitch or contact page | 33 | The firm's own site, or search results pointing to its official form |
| Email | 19 | Only addresses the firm publishes itself; no guessed or paid-database emails |

Most firms prefer their pitch form or a warm intro over cold email. Two addresses seen only on third-party
sites (info@reachcapital.com, contact@sosv.com) are marked as unconfirmed in the Notes column.

## Known gaps

- About 30 of the top-100 websites were never read: the cloud environment stopped accepting new sites after
  126, so batches 7 to 9 of 9 were never added.
- GSV, JFF, Omidyar, Imaginable Futures, Orbit and Edovate block automated reading.
- Family offices and angels near the top with no website (Nexus, Panthera, Wicklow, Pinnacle, Magna,
  Scot Chisholm) need LinkedIn or a warm intro.
- Rows from directories other than Shizune need checking before outreach. 616 rows have no country.
- The repo is a GitHub Pages site; if it is public, this fundraising list is publicly visible.

## Setup notes

- The personal cloud environment **"volunteerium"** allows the 6 directory sites plus about 120 investor
  website hosts. The Default environment is unchanged.
- To refresh the data, save Shizune pages to a folder, then run:
  `python3 -I research/investors/import_shizune.py <folder> [more folders]` followed by
  `python3 research/investors/build_investor_list.py`.

## Suggested next steps

1. Check the score 4–5 rows (135) by hand, starting with the Top 100 contacts sheet.
2. Find warm-intro paths through founders in each investor's portfolio, and fill in the tracker columns.
3. Add Crunchbase, PitchBook, Dealroom or OpenVC exports (filtered to education/HR tech, pre-seed/seed,
   family offices and angels) to grow the list further.
4. Decide whether the list should move out of this repo into somewhere private.
