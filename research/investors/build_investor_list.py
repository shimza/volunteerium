"""Build the lifelong-learning / skills investor target list (CSV + XLSX).

Run: python3 research/investors/build_investor_list.py
Only public, organisation-level information is recorded. No personal emails or
phone numbers: approach routes point to websites, pitch forms or warm intros.
"""
import csv
import re
import os

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

HERE = os.path.dirname(os.path.abspath(__file__))

V = "Verified (web search, Dec 2026)"
K = "Public record, pre-2026 - confirm current activity"

S_REACH = "https://app.dealroom.co/news/note/reach-capital-closes-265m-fund-v-to-back-ai-startups-in-learning-health-and-work"
S_BRIGHT = "https://www.edtechdigest.com/2026/09/16/investors-follow-learning-into-the-workplace/"
S_PEONY = "https://www.peony.ink/blog/top-edtech-investors"
S_FUNDR = "https://fundraisly.com/investors/edtech"
S_NMP = "https://newmarketpitch.com/blogs/news/edtech-top-investors"
S_VEST = "https://www.vestbee.com/blog/articles/top-european-vc-funds-investing-in-edtech-startups"
S_F4 = "https://f4.fund/investors/hr-tech/edtech"
S_MEDLY = "https://arabfounders.net/en/medly-ai-raises-8m-seed-ai-tutoring/"
S_EDUM = "https://www.fenews.co.uk/education/edumentors-raised-2m-seed-investment-to-create-worlds-first-human-ai-tutor/"
S_ARIS = "https://www.prnewswire.com/news-releases/aristotle-secures-5m-to-replace-the-chatbot-with-high-dosage-ai-tutoring-for-students-302880500.html"
S_ACAD = "https://tech.eu/2026/09/15/academyai-raises-ps165m-to-close-the-workplace-ai-skills-gap/"
S_EVOL = "https://seedtable.com/companies/evolytes/funding-rounds/seed-2025-04"
S_LINGO = "https://pulse2.com/lingo-education-tech-company-raises-2-25-million-seed/"
S_SIGIQ = "https://quickmarketpitch.com/blogs/news/ai-personal-tutors-funding"
S_LL = "https://www.prnewswire.com/news-releases/learnlaunch-fund--accelerator-announces-2025-breakthrough-to-scale-cohort-302480291.html"
S_RING = "https://events.ringcentral.com/events/edtech-investor-unpitch-7e1b8202-475c-4960-8228-d7b090c8a3db"

COLUMNS = [
    "Name", "Investor type", "HQ city", "Country", "Region", "Stages",
    "Typical check (USD)", "Thesis fit", "Fit score (1-5)",
    "Learning/skills portfolio examples", "Website", "Recent signal",
    "Verification", "Source",
]

# (name, type, city, country, region, stages, check, thesis, score,
#  portfolio, website, signal, verification, source)
ROWS = [
    # ---------- Specialist edtech / learning & work VCs ----------
    ("Reach Capital", "VC - edtech/workforce specialist", "San Francisco", "USA", "North America", "Pre-seed to Series B", "$500K-$5M", "AI for learning, health and work; lifelong learning", 5, "Outschool", "https://reachcapital.com", "Closed $265M Fund V (Aug 2026) for AI startups in learning, health and work", V, S_REACH),
    ("Owl Ventures", "VC - edtech specialist", "San Francisco", "USA", "North America", "Pre-seed to pre-IPO", "$1M-$50M+", "Full-spectrum education: K12, higher ed, workforce", 5, "See owlvc.com portfolio", "https://owlvc.com", "Led rounds incl. a 2025 seed", V, S_NMP),
    ("Learn Capital", "VC - edtech specialist", "San Francisco", "USA", "North America", "Seed to growth", "$3M-$25M", "Human capital development, lifelong learning, workforce training", 5, "Udemy, Edmodo", "https://learn.vc", "Symba seed (2025) listed in directories", V, S_FUNDR),
    ("GSV Ventures", "VC - edtech specialist", "Chicago / San Francisco", "USA", "North America", "Seed to Series B", "$1M-$10M", "Pre-K to Gray: learning across the lifespan", 5, "ClassDojo, Degreed", "https://gsv.ventures", "Frequently named top edtech investor in 2026 lists", V, S_PEONY),
    ("Emerge Education", "VC - edtech/future of work", "London", "UK", "Europe", "Pre-seed, seed", "$250K-$2M", "Human capital development: consumer learning, careers, AI at work", 5, "See emerge.education portfolio", "https://emergecapital.vc", "~$75M pre-seed fund for human capital development", V, S_VEST),
    ("Brighteye Ventures", "VC - edtech/'HumanOS'", "Brussels / Paris", "Belgium", "Europe", "Pre-seed to Series A", "$500K-$5M", "AI learning, productivity, talent tech, labour infrastructure", 5, "See brighteyevc.com portfolio", "https://www.brighteyevc.com", "Fund III first close $72M (Sep 2026), thesis widened to 'HumanOS'", V, S_BRIGHT),
    ("Educapital", "VC - edtech/future of work", "Paris", "France", "Europe", "Seed to Series B", "$1M-$8M", "Edtech and future of work", 5, "See educapital.fr", "https://educapitalvc.com", "Most equity rounds in one 2025 research set", V, S_NMP),
    ("JFF Ventures", "Impact VC - workforce", "Boston", "USA", "North America", "Pre-seed, seed", "$250K-$2M", "Future of work, workforce mobility, economic advancement", 5, "", "https://www.jff.org/what-we-do/impact-stories/jff-ventures/", "Named as active 2026 edtech/workforce investor", V, S_PEONY),
    ("WGU Labs", "University-affiliated venture/innovation lab", "Salt Lake City", "USA", "North America", "Pre-seed, seed", "$100K-$1M", "Post-secondary learning, student success, workforce", 4, "", "https://www.wgulabs.org", "Named in 2026 edtech investor lists", V, S_PEONY),
    ("Edovate Capital", "VC - edtech specialist", "New York", "USA", "North America", "Seed to Series A", "$500K-$3M", "Edtech, K12 to workforce", 4, "", "https://www.edovatecapital.com", "Named in 2026 edtech investor lists", V, S_FUNDR),
    ("New Markets Venture Partners", "VC - edtech/workforce", "Bethesda, MD", "USA", "North America", "Seed to Series B", "$1M-$5M", "Education and workforce tech, impact", 5, "", "https://www.newmarketsvp.com", "", K, ""),
    ("Rethink Education", "VC - edtech specialist", "New York", "USA", "North America", "Seed to Series B", "$500K-$5M", "Learning and workforce, 'new economy' skills", 5, "", "https://www.rethinkeducation.com", "", K, ""),
    ("Achieve Partners (formerly University Ventures)", "PE/VC - workforce", "New York", "USA", "North America", "Growth / buyout, some venture", "$5M+", "Apprenticeship, pathways to employment, skills", 4, "", "https://www.achievepartners.com", "", K, ""),
    ("Firework Ventures", "VC - future of work/learning", "Oakland", "USA", "North America", "Seed to Series A", "$500K-$3M", "Future of work, learning, economic mobility", 5, "", "https://www.fireworkventures.com", "", K, ""),
    ("WorkLife Ventures", "VC - future of work seed", "San Francisco", "USA", "North America", "Pre-seed, seed", "$250K-$1M", "Future of work, creator/education tools", 4, "", "https://www.worklife.vc", "", K, ""),
    ("Bloomberg Beta", "VC - future of work", "San Francisco", "USA", "North America", "Pre-seed, seed", "$250K-$1.5M", "Future of work, AI, how people learn and work", 4, "", "https://www.bloombergbeta.com", "", K, ""),
    ("Kapor Capital", "Impact VC", "Oakland", "USA", "North America", "Seed to Series A", "$100K-$1M", "Gap-closing: access to education and opportunity", 4, "", "https://www.kaporcapital.com", "Named among 2026 edtech investors", V, S_FUNDR),
    ("Better Ventures", "Impact VC", "Oakland", "USA", "North America", "Pre-seed, seed", "$250K-$1M", "Economic opportunity, future of work, learning", 4, "", "https://www.better.vc", "", K, ""),
    ("Rethink Impact", "Impact VC - women-led", "Washington DC / NYC", "USA", "North America", "Series A+", "$1M-$5M", "Women-led impact companies incl. education", 3, "", "https://rethinkimpact.com", "", K, ""),
    ("Copper Wire Ventures", "VC - women-led learning & work", "USA", "USA", "North America", "Pre-seed, seed", "$100K-$500K", "Women-led companies in learning and work", 4, "", "", "Hosted edtech investor 'unpitch' events", V, S_RING),
    ("27V (Twenty Seven Ventures)", "VC - micro fund", "USA", "USA", "North America", "Pre-seed, seed", "$50K-$250K", "Edtech and future of work", 4, "", "", "Listed as active small-check edtech/future of work investor", V, S_F4),
    ("Hustle Fund", "VC - pre-seed generalist", "San Francisco", "USA", "North America", "Pre-seed", "$25K-$150K", "Generalist; publishes an edtech market map", 3, "", "https://www.hustlefund.vc", "Published edtech market map for investors", V, "https://www.hustlefund.vc/edtech-market-map"),
    ("Precursor Ventures", "VC - pre-seed generalist", "San Francisco", "USA", "North America", "Pre-seed", "$100K-$500K", "Generalist, first-check, backs edtech", 3, "", "https://precursorvc.com", "", K, ""),
    ("Village Global", "VC - pre-seed generalist", "San Francisco", "USA", "North America", "Pre-seed, seed", "$100K-$1M", "Generalist network-driven fund", 2, "", "https://www.villageglobal.vc", "", K, ""),
    ("Union Square Ventures", "VC - multi-stage", "New York", "USA", "North America", "Seed to Series B", "$1M-$10M", "Historic learning thesis (online education)", 4, "Duolingo, Codecademy, Skillshare", "https://www.usv.com", "", K, ""),
    ("Kleiner Perkins", "VC - multi-stage", "Menlo Park", "USA", "North America", "Seed to growth", "$1M-$50M", "Generalist with learning exposure", 3, "Coursera", "https://www.kleinerperkins.com", "", K, ""),
    ("NEA", "VC - multi-stage", "Menlo Park", "USA", "North America", "Seed to growth", "$1M-$50M", "Generalist with learning exposure", 3, "Coursera", "https://www.nea.com", "", K, ""),
    ("True Ventures", "VC - seed/early", "San Francisco", "USA", "North America", "Seed to Series A", "$1M-$5M", "Generalist; AI tutoring seed in 2026", 4, "Aristotle (AI tutoring)", "https://trueventures.com", "Co-invested $5M seed in Aristotle (2026)", V, S_ARIS),
    ("Left Lane Capital", "VC - growth", "New York", "USA", "North America", "Series B+", "$10M+", "Consumer internet incl. edtech", 2, "GoStudent", "https://www.leftlanecap.com", "", K, ""),
    ("Felix Capital", "VC - early/growth", "London", "UK", "Europe", "Seed to Series B", "$2M-$15M", "Consumer; led AI tutoring seed", 4, "Medly AI", "https://www.felixcap.com", "Led Medly AI seed round", V, S_MEDLY),
    ("Eka Ventures", "Impact VC", "London", "UK", "Europe", "Pre-seed to Series A", "$500K-$3M", "Consumer impact: health, education, sustainability", 4, "Medly AI", "https://www.ekavc.com", "Existing investor in Medly AI's seed", V, S_MEDLY),
    ("Ada Ventures", "VC - inclusive seed", "London", "UK", "Europe", "Pre-seed, seed", "$250K-$2M", "Overlooked founders; education, health", 4, "Medly AI", "https://www.adaventures.com", "Existing investor in Medly AI's seed", V, S_MEDLY),
    ("Episode 1 Ventures", "VC - seed", "London", "UK", "Europe", "Seed", "$500K-$2M", "UK seed generalist", 3, "Medly AI (GP invested)", "https://www.episode1.com", "GP Hector Mason invested in Medly AI", V, S_MEDLY),
    ("Creator Fund", "VC - student/university founders", "London", "UK", "Europe", "Pre-seed, seed", "$100K-$1M", "University-originated startups", 3, "Medly AI (venture partner invested)", "https://www.creatorfund.co.uk", "Venture partner Al Giles invested in Medly AI", V, S_MEDLY),
    ("Bethnal Green Ventures", "Impact VC / accelerator", "London", "UK", "Europe", "Pre-seed", "$60K-$500K", "Tech for good incl. education & skills", 4, "", "https://bethnalgreenventures.com", "", K, ""),
    ("Mustard Seed MAZE", "Impact VC", "London", "UK", "Europe", "Seed to Series A", "$500K-$3M", "Impact incl. education and economic inclusion", 3, "", "https://www.mustardseedmaze.vc", "", K, ""),
    ("Almi Invest", "Government-backed VC", "Stockholm", "Sweden", "Europe", "Pre-seed, seed", "$100K-$1M", "Edtech and future of work (among sectors)", 3, "", "https://www.almi.se/almi-invest/", "Listed among European edtech VCs", V, "https://www.vestbee.com/insights/articles/top-european-vc-funds-investing-in-edtech-startups"),
    ("DN Capital", "VC - early/growth", "London / Berlin", "UK", "Europe", "Seed to Series B", "$1M-$15M", "Generalist; marketplace edtech", 2, "GoStudent", "https://www.dncapital.com", "", K, ""),
    ("Northzone", "VC - multi-stage", "Stockholm / London", "Sweden", "Europe", "Seed to growth", "$1M-$30M", "Generalist with learning exposure", 2, "Kahoot!", "https://northzone.com", "", K, ""),
    ("Clover (micro-VC)", "VC - micro, evergreen", "Europe", "Europe", "Europe", "Pre-seed, seed", "$100K-$500K", "Work- and education-centric startups", 4, "", "", "Closed EUR 30M evergreen fund for work & education startups", V, S_BRIGHT),
    ("Bossa Invest", "VC - early stage", "Sao Paulo", "Brazil", "Latin America", "Pre-seed, seed", "$50K-$500K", "Generalist; very active in LatAm edtech", 3, "", "https://www.bossainvest.com", "Named among top edtech deal-count investors", V, S_FUNDR),
    ("Peak XV Partners (ex-Sequoia India & SEA)", "VC - multi-stage", "Bengaluru / Singapore", "India", "Asia", "Seed to growth", "$1M-$50M", "Generalist; deep edtech history", 3, "BYJU'S, Unacademy", "https://www.peakxv.com", "", K, ""),
    ("Blume Ventures", "VC - early stage", "Mumbai", "India", "Asia", "Seed to Series A", "$500K-$3M", "Indian early-stage generalist", 3, "Unacademy", "https://blume.vc", "", K, ""),
    ("Accel (India)", "VC - multi-stage", "Bengaluru", "India", "Asia", "Seed to growth", "$1M-$20M", "Generalist with edtech exposure", 2, "Vedantu", "https://www.accel.com", "", K, ""),
    ("East Ventures", "VC - early stage", "Jakarta / Singapore", "Indonesia", "Asia", "Seed to Series A", "$250K-$3M", "SEA generalist; edtech exposure", 3, "Ruangguru", "https://east.vc", "", K, ""),
    ("Kaizenvest", "PE/VC - education specialist", "Singapore", "Singapore", "Asia", "Series A to growth", "$2M-$20M", "Education and edtech across Asia", 4, "", "https://www.kaizenvest.com", "", K, ""),
    ("TLcom Capital", "VC - Africa", "Lagos / Nairobi / London", "Nigeria", "Africa", "Seed to Series B", "$1M-$10M", "African tech incl. edtech", 3, "uLesson", "https://tlcomcapital.com", "", K, ""),
    ("Raed Ventures", "VC - early stage", "Riyadh", "Saudi Arabia", "Middle East", "Seed to Series A", "$500K-$5M", "Saudi/MENA tech incl. edtech", 3, "Noon Academy", "https://raed.vc", "", K, ""),
    ("Antler", "VC - pre-seed / venture builder", "Singapore (global)", "Singapore", "Global", "Pre-seed", "$100K-$250K", "Generalist; frequent edtech pre-seed", 3, "", "https://www.antler.co", "Named among active edtech investors", V, S_FUNDR),
    ("Enzia Ventures", "VC - early stage", "USA", "USA", "North America", "Pre-seed, seed", "$100K-$1M", "Edtech among focus areas", 3, "", "", "Named among active edtech investors", V, S_FUNDR),

    # ---------- Corporate / strategic investors ----------
    ("Duolingo (strategic)", "Corporate / strategic", "Pittsburgh", "USA", "North America", "Seed, strategic", "Varies", "Language and AI learning", 4, "SigIQ.ai", "https://www.duolingo.com", "Strategic backer of SigIQ.ai $9.5M seed (Apr 2025)", V, S_SIGIQ),
    ("Pearson Ventures", "Corporate VC", "London", "UK", "Europe", "Seed to growth", "$1M-$10M", "Lifelong learning, assessment, workforce skills", 5, "", "https://plc.pearson.com", "", K, ""),
    ("Prosus Ventures", "Corporate VC", "Amsterdam", "Netherlands", "Europe", "Series A to growth", "$5M-$100M", "Edtech is a core Prosus segment", 4, "Udemy, Brainly, GoStudent", "https://www.prosus.com", "", K, ""),
    ("Bertelsmann Investments / Bertelsmann Education Group", "Corporate (Mohn family-controlled)", "Gutersloh / Berlin", "Germany", "Europe", "Series A to growth", "$5M+", "Online learning, healthcare education, workforce", 4, "Udacity, Relias", "https://www.bertelsmann.com", "", K, ""),
    ("LEGO Ventures (KIRKBI)", "Family-office-backed corporate VC", "Billund / London", "Denmark", "Europe", "Seed to Series B", "$1M-$10M", "Learning through play, creativity, skills", 4, "", "https://www.legoventures.com", "", K, ""),
    ("Tencent", "Corporate investor", "Shenzhen", "China", "Asia", "Series A to growth", "$10M+", "Global edtech exposure", 2, "GoStudent, BYJU'S", "https://www.tencent.com", "", K, ""),
    ("Workday Ventures", "Corporate VC", "Pleasanton, CA", "USA", "North America", "Series A+", "$2M-$10M", "HR, skills, talent and learning tech", 4, "", "https://www.workday.com/en-us/company/about-workday/workday-ventures.html", "", K, ""),
    ("ECMC Group (education investing)", "Nonprofit corporate investor", "Minneapolis", "USA", "North America", "Seed to growth", "$1M-$10M", "Career and technical education, workforce", 4, "", "https://www.ecmcgroup.org", "", K, ""),
    ("Strada Education Foundation", "Nonprofit / impact investor", "Indianapolis", "USA", "North America", "Seed to growth", "Varies", "Education-to-employment pathways", 5, "", "https://stradaeducation.org", "", K, ""),

    # ---------- Family offices & family-backed impact capital ----------
    ("Emerson Collective", "Family office (Laurene Powell Jobs)", "Palo Alto", "USA", "North America", "Seed to growth + philanthropy", "Varies", "Education, economic mobility; venture + philanthropy", 5, "XQ Institute (founded)", "https://www.emersoncollective.com", "Listed in family-office education directories", V, "https://familyofficelist.com/lists/family-offices-investing-in-education/"),
    ("Omidyar Network", "Family-backed philanthropic investment firm", "Redwood City", "USA", "North America", "Grants + early-stage equity", "Varies", "Responsible tech, economic opportunity, future of work", 4, "", "https://omidyar.com", "", K, ""),
    ("Imaginable Futures", "Family-backed impact investor (Omidyar spin-out)", "Redwood City / global", "USA", "Global", "Seed to Series B + grants", "$500K-$5M", "Learning across a lifetime, learner-parents, economic mobility", 5, "", "https://www.imaginablefutures.com", "", K, ""),
    ("Chan Zuckerberg Initiative", "Family-backed LLC", "Redwood City", "USA", "North America", "Grants, some investing", "Varies", "Education, AI for learning", 4, "", "https://chanzuckerberg.com", "", K, ""),
    ("Bezos Expeditions", "Family office (Jeff Bezos)", "Seattle", "USA", "North America", "Seed to growth", "$1M+", "Generalist early-stage tech", 2, "", "https://www.bezosexpeditions.com", "", K, ""),
    ("Hillspire (Eric & Wendy Schmidt)", "Family office", "Menlo Park", "USA", "North America", "Varies", "Varies", "Tech, AI, science; Schmidt Sciences talent programmes", 3, "", "https://www.hillspire.com", "", K, ""),
    ("ICONIQ", "Multi-family office / growth investor", "San Francisco", "USA", "North America", "Series B to growth", "$10M+", "Enterprise software incl. learning/HR tech", 2, "", "https://www.iconiq.com", "", K, ""),
    ("Wicklow Capital", "Family office (reported)", "Chicago", "USA", "North America", "Seed to growth", "$500K-$5M", "Generalist; AI tutoring seed 2026", 4, "Aristotle (AI tutoring)", "", "Co-invested $5M seed in Aristotle (2026)", V, S_ARIS),
    ("Pinnacle Private Ventures", "Family-office-owned VC", "USA", "USA", "North America", "Seed", "$1M-$3M", "Led STEM edtech seed", 4, "LINGO", "", "Led LINGO $2.25M seed (Nov 2024)", V, S_LINGO),
    ("Magna Investments", "Private investment fund", "Abu Dhabi", "UAE", "Middle East", "Seed", "$1M-$3M", "Led human+AI tutoring seed", 4, "Edumentors", "", "Led Edumentors $2M seed (Sep 2025)", V, S_EDUM),
    ("Pekron Family Office", "Single family office", "Europe", "Europe", "Europe", "Seed", "$500K-$2M", "Co-led learning (math) seed", 4, "Evolytes", "", "Co-led Evolytes seed (Apr 2025)", V, S_EVOL),
    ("Nexus Family Office", "Family office", "UK", "UK", "Europe", "Pre-seed", "$250K-$1M", "Workplace AI skills", 5, "AcademyAI", "", "Invested in AcademyAI GBP1.65M pre-seed (2026)", V, S_ACAD),
    ("Panthera Family Office", "Family office", "UK", "UK", "Europe", "Pre-seed", "$250K-$1M", "Workplace AI skills", 5, "AcademyAI", "", "Invested in AcademyAI GBP1.65M pre-seed (2026)", V, S_ACAD),
    ("Unilazer Ventures (Ronnie Screwvala)", "Family office", "Mumbai", "India", "Asia", "Seed to growth", "$500K-$10M", "Upskilling and higher-ed online learning", 5, "upGrad (founder)", "https://www.unilazer.com", "", K, ""),
    ("Jacobs Foundation", "Family-founded foundation + impact investor", "Zurich", "Switzerland", "Europe", "Fund LP + direct, grants", "Varies", "Learning science, edtech evidence, child & youth learning", 4, "", "https://jacobsfoundation.org", "", K, ""),
    ("Lemann Foundation / Gera Capital", "Family-backed foundation & education investor (Lemann)", "Sao Paulo", "Brazil", "Latin America", "Varies", "Varies", "Education quality and access in Brazil", 4, "", "https://fundacaolemann.org.br", "", K, ""),
    ("Ferd (Ferd Social Entrepreneurs)", "Family investment company (Andresen family)", "Oslo", "Norway", "Europe", "Seed to growth", "Varies", "Social entrepreneurship incl. education & inclusion", 3, "", "https://ferd.no", "", K, ""),
    ("Walton Family Foundation", "Family foundation (program-related investments)", "Bentonville, AR", "USA", "North America", "Grants, PRIs", "Varies", "K12 innovation, pathways", 3, "", "https://www.waltonfamilyfoundation.org", "", K, ""),
    ("Charles and Lynn Schusterman Family Philanthropies", "Family philanthropy", "Tulsa", "USA", "North America", "Grants", "Varies", "Education, economic mobility", 3, "", "https://www.schusterman.org", "", K, ""),
    ("Overdeck Family Foundation", "Family foundation", "New York", "USA", "North America", "Grants", "Varies", "Learning outside school, K12 math, edtech evidence", 3, "", "https://overdeck.org", "", K, ""),
    ("Siegel Family Endowment", "Family foundation", "New York", "USA", "North America", "Grants", "Varies", "Learning, workforce and infrastructure in a tech-driven world", 4, "", "https://www.siegelendowment.org", "", K, ""),
    ("Raikes Foundation", "Family foundation", "Seattle", "USA", "North America", "Grants", "Varies", "Youth learning and opportunity", 3, "", "https://raikesfoundation.org", "", K, ""),
    ("Michael & Susan Dell Foundation", "Family foundation", "Austin", "USA", "North America", "Grants, impact investing", "Varies", "Education and economic opportunity (US, India, South Africa)", 3, "", "https://www.dell.org", "", K, ""),
    ("Arnold Ventures", "Family philanthropy (LLC)", "Houston / New York", "USA", "North America", "Grants", "Varies", "Higher-ed and workforce policy, evidence", 2, "", "https://www.arnoldventures.org", "", K, ""),
    ("Ballmer Group", "Family philanthropy", "Seattle / LA", "USA", "North America", "Grants", "Varies", "Economic mobility", 2, "", "https://ballmergroup.org", "", K, ""),
    ("Stand Together (incl. Ventures Lab)", "Philanthropic community (Koch)", "Arlington, VA", "USA", "North America", "Grants + venture", "Varies", "Education innovation, self-directed learning", 4, "", "https://standtogether.org", "", K, ""),
    ("Bill & Melinda Gates Foundation (Strategic Investment Fund)", "Foundation + PRIs/equity", "Seattle", "USA", "Global", "Grants, PRIs, equity", "Varies", "Postsecondary success, K12 math, AI for learning", 3, "", "https://www.gatesfoundation.org", "", K, ""),
    ("Lumina Foundation (Lumina Impact Ventures)", "Foundation + venture", "Indianapolis", "USA", "North America", "Seed to Series A", "$250K-$2M", "Post-high-school credentials and learning", 5, "", "https://www.luminafoundation.org", "", K, ""),
    ("Kauffman Foundation", "Foundation", "Kansas City", "USA", "North America", "Grants", "Varies", "Entrepreneurship and education", 2, "", "https://www.kauffman.org", "", K, ""),
    ("William and Flora Hewlett Foundation", "Family foundation", "Menlo Park", "USA", "North America", "Grants", "Varies", "Deeper learning, open educational resources", 2, "", "https://hewlett.org", "", K, ""),
    ("Mastercard Foundation", "Foundation", "Toronto", "Canada", "Africa", "Grants, edtech fellowship", "Varies", "Youth employment and edtech in Africa", 3, "", "https://mastercardfdn.org", "", K, ""),
    ("NewSchools Venture Fund", "Venture philanthropy", "Oakland", "USA", "North America", "Seed (grant/equity)", "$100K-$750K", "K12 innovation, edtech", 3, "", "https://www.newschools.org", "", K, ""),
    ("Draper Richards Kaplan Foundation", "Venture philanthropy", "San Francisco", "USA", "Global", "Early-stage grants", "$300K over 3 yrs", "Early-stage social ventures incl. education", 3, "", "https://www.drkfoundation.org", "", K, ""),

    # ---------- Accelerators / first-cheque programmes ----------
    ("LearnLaunch Fund + Accelerator", "Accelerator + seed fund", "Boston", "USA", "North America", "Pre-seed, seed", "$50K-$500K", "K12 through lifelong learning and workforce", 5, "", "https://learnlaunch.org", "2025 Breakthrough to Scale cohort announced", V, S_LL),
    ("Y Combinator", "Accelerator", "San Francisco", "USA", "Global", "Pre-seed", "$500K standard deal", "Generalist; many AI learning startups", 3, "Codecademy, Lambda School", "https://www.ycombinator.com", "", K, ""),
    ("Techstars", "Accelerator", "Global", "USA", "Global", "Pre-seed", "$20K-$120K", "Generalist programmes", 2, "", "https://www.techstars.com", "", K, ""),
    ("4.0 (4.0 Schools)", "Pre-seed edtech programme", "New Orleans", "USA", "North America", "Idea / pre-seed", "Small grants", "Education entrepreneurs", 3, "", "https://4pt0.org", "", K, ""),
    ("Village Capital", "Accelerator / impact", "Washington DC", "USA", "Global", "Pre-seed, seed", "Programme + pre-commit", "Education, workforce, financial health", 3, "", "https://vilcap.com", "", K, ""),

    # ---------- Named angels (public deal records) ----------
    ("Jean Hammond", "Angel (GP, LearnLaunch)", "Boston", "USA", "North America", "Pre-seed, seed", "$25K-$100K", "Edtech across the learner lifespan", 5, "Medly AI", "https://learnlaunch.org", "Angel in Medly AI seed", V, S_MEDLY),
    ("Scot Chisholm", "Angel (founder, Classy)", "San Diego", "USA", "North America", "Seed", "$25K-$100K", "Social impact, AI tutoring", 4, "Edumentors", "", "Angel in Edumentors $2M seed (Sep 2025)", V, S_EDUM),
    ("Hector Mason", "Angel / GP Episode 1", "London", "UK", "Europe", "Seed", "$25K-$100K", "UK seed", 3, "Medly AI", "https://www.episode1.com", "Angel in Medly AI", V, S_MEDLY),
    ("Al Giles", "Angel / Venture Partner, Creator Fund", "London", "UK", "Europe", "Pre-seed, seed", "$10K-$50K", "Student founders, edtech", 3, "Medly AI", "https://www.creatorfund.co.uk", "Angel in Medly AI", V, S_MEDLY),
    ("Andrey Dobrynin", "Angel (CEO, InvestEngine)", "London", "UK", "Europe", "Seed", "$10K-$50K", "Consumer fintech/edtech", 3, "Medly AI", "", "Angel in Medly AI", V, S_MEDLY),
    ("Brianne Kimmel", "Angel / GP WorkLife", "San Francisco", "USA", "North America", "Pre-seed, seed", "$50K-$500K", "Future of work, learning tools", 4, "", "https://www.worklife.vc", "", K, ""),
    ("Tim Ferriss", "Angel", "Austin", "USA", "North America", "Seed", "Varies", "Consumer, self-improvement, learning", 3, "Duolingo (early)", "https://tim.blog", "", K, ""),
    ("Mark Cuban", "Angel", "Dallas", "USA", "North America", "Seed+", "Varies", "Generalist; education-curious", 2, "", "", "", K, ""),
    ("Jason Calacanis / LAUNCH", "Angel / fund", "San Francisco", "USA", "North America", "Pre-seed, seed", "$25K-$125K", "Generalist; runs accelerator", 2, "", "https://www.launch.co", "", K, ""),
    ("Gaurav Munjal", "Angel (co-founder, Unacademy)", "Bengaluru", "India", "Asia", "Pre-seed, seed", "$10K-$100K", "Edtech, consumer", 4, "", "", "", K, ""),
    ("Ankur Warikoo", "Angel / creator", "New Delhi", "India", "Asia", "Pre-seed, seed", "$10K-$50K", "Creator-led learning, consumer", 3, "", "https://warikoo.com", "", K, ""),
    ("Kunal Shah", "Angel (founder, CRED)", "Bengaluru", "India", "Asia", "Seed", "$25K-$250K", "Generalist consumer", 2, "", "", "", K, ""),

    # ---------- Angel networks & platforms (gateways to many more angels) ----------
    ("Angel Capital Association", "Angel network directory", "USA", "USA", "North America", "Pre-seed, seed", "Varies", "Directory of 200+ US angel groups", 3, "", "https://www.angelcapitalassociation.org", "Use member directory to find edtech-active groups", K, ""),
    ("AngelList", "Angel/syndicate platform", "San Francisco", "USA", "Global", "Pre-seed, seed", "Varies", "Search syndicates tagged education / future of work", 3, "", "https://www.angellist.com", "", K, ""),
    ("Hustle Fund Angel Squad", "Angel community", "San Francisco", "USA", "Global", "Pre-seed", "$1K-$25K each", "Large angel community co-investing with Hustle Fund", 3, "", "https://www.angelsquad.co", "", K, ""),
    ("Gaingels", "Angel syndicate (LGBTQ+ & allies)", "USA", "USA", "Global", "Seed to growth", "$50K-$1M syndicate", "Generalist", 2, "", "https://gaingels.com", "", K, ""),
    ("Golden Seeds", "Angel network (women-led)", "New York", "USA", "North America", "Seed", "$100K-$1M", "Women-led companies", 3, "", "https://goldenseeds.com", "", K, ""),
    ("Keiretsu Forum", "Angel network", "San Francisco (global chapters)", "USA", "Global", "Seed to Series A", "$250K-$2M", "Generalist; global chapters", 2, "", "https://www.keiretsuforum.com", "", K, ""),
    ("Tech Coast Angels", "Angel network", "Southern California", "USA", "North America", "Seed", "$100K-$1M", "Generalist", 2, "", "https://www.techcoastangels.com", "", K, ""),
    ("Band of Angels", "Angel network", "Silicon Valley", "USA", "North America", "Seed", "$100K-$1M", "Generalist tech", 2, "", "https://www.bandangels.com", "", K, ""),
    ("New York Angels", "Angel network", "New York", "USA", "North America", "Seed", "$100K-$1M", "Generalist tech", 2, "", "https://www.newyorkangels.com", "", K, ""),
    ("Launchpad Venture Group", "Angel network", "Boston", "USA", "North America", "Seed", "$100K-$1M", "Generalist tech", 2, "", "https://www.launchpadventuregroup.com", "", K, ""),
    ("Hyde Park Angels", "Angel network", "Chicago", "USA", "North America", "Seed", "$100K-$1M", "Midwest tech", 2, "", "https://www.hydeparkangels.com", "", K, ""),
    ("Alliance of Angels", "Angel network", "Seattle", "USA", "North America", "Seed", "$100K-$1M", "Pacific NW tech", 2, "", "https://www.allianceofangels.com", "", K, ""),
    ("Houston Angel Network", "Angel network", "Houston", "USA", "North America", "Seed", "$100K-$1M", "Generalist", 2, "", "https://www.houstonangelnetwork.org", "", K, ""),
    ("Central Texas Angel Network", "Angel network", "Austin", "USA", "North America", "Seed", "$100K-$1M", "Generalist", 2, "", "https://www.centraltexasangelnetwork.com", "", K, ""),
    ("UK Business Angels Association", "Angel network directory", "London", "UK", "Europe", "Pre-seed, seed", "Varies", "UK angel groups (SEIS/EIS eligible deals)", 3, "", "https://www.ukbaa.org.uk", "", K, ""),
    ("Cambridge Angels", "Angel network", "Cambridge", "UK", "Europe", "Seed", "$100K-$1M", "Deep tech and software", 2, "", "https://www.cambridgeangels.com", "", K, ""),
    ("EBAN", "European angel network federation", "Brussels", "Belgium", "Europe", "Pre-seed, seed", "Varies", "Directory of European angel groups", 3, "", "https://www.eban.org", "", K, ""),
    ("Indian Angel Network", "Angel network", "New Delhi", "India", "Asia", "Seed", "$100K-$1M", "Generalist incl. edtech", 3, "", "https://www.indianangelnetwork.com", "", K, ""),
    ("Mumbai Angels", "Angel network", "Mumbai", "India", "Asia", "Seed", "$100K-$1M", "Generalist incl. edtech", 3, "", "https://www.mumbaiangels.com", "", K, ""),
    ("LetsVenture", "Angel platform", "Bengaluru", "India", "Asia", "Pre-seed, seed", "Varies", "Indian angel platform; edtech syndicates", 3, "", "https://www.letsventure.com", "", K, ""),
    ("Sydney Angels", "Angel network", "Sydney", "Australia", "Oceania", "Seed", "$100K-$1M", "Generalist", 2, "", "https://www.sydneyangels.net.au", "", K, ""),
    ("Republic", "Equity crowdfunding / angel platform", "New York", "USA", "Global", "Pre-seed to Series A", "Community round", "Retail + accredited investors; mission-driven consumer", 3, "", "https://republic.com", "", K, ""),
    ("Wefunder", "Equity crowdfunding platform", "San Francisco", "USA", "North America", "Pre-seed to Series A", "Community round up to $5M", "Community rounds; strong fit for learner-owned communities", 3, "", "https://wefunder.com", "", K, ""),
]

D = "Directory listing (Dec 2026) - unverified"
S_FOL = "https://familyofficelist.com/lists/family-offices-investing-in-education/"
S_ELL1 = "https://www.ellty.com/blog/edtech-investors"
S_ELL2 = "https://www.ellty.com/blog/higher-education-investors"
S_ELL3 = "https://www.ellty.com/blog/elearning-investors"
S_PK = "https://pitchkit.net/investors/sector/edtech"
S_SUB = "https://newcurrent.substack.com/p/the-seed-100-barely-covers-edtech"

# Added from the directory pages fetched in Dec 2026. Family offices whose
# "education" tag only meant educating the family (wealth managers) are left out.
DIRECTORY_ROWS = [
    # familyofficelist.com - family offices with an education investment focus
    ("Tethys SAS (Bettencourt-Meyers family)", "Single family office", "Neuilly-sur-Seine", "France", "Europe", "Varies", "", "Healthcare, digital health, education technology, software", 3, "", "", "Listed as investing in education technology", D, S_FOL),
    ("Burman Family Holdings (Dabur Group)", "Single family office", "New Delhi", "India", "Asia", "Early stage", "", "Early-stage companies incl. education, healthcare, media", 3, "", "", "Listed as investing in early-stage education", D, S_FOL),
    ("Catamaran Ventures (Murthy family)", "Single family office", "Bengaluru", "India", "Asia", "Growth VC, PE", "", "Consumer, fintech, enterprise apps, education", 3, "", "", "Education listed as an area of interest", D, S_FOL),
    ("Claypond Capital (Manipal Group)", "Single family office", "Bengaluru", "India", "Asia", "VC, PE", "", "AI, healthtech, fintech, education", 4, "", "", "Education-group family office founded 2024", D, S_FOL),
    ("Heartland A/S (Holch Povlsen family)", "Single family office", "Aarhus", "Denmark", "Europe", "Varies", "", "Technology, sustainability, education", 3, "", "", "Education listed among investment areas", D, S_FOL),
    ("Patel Family Office", "Single family office", "Frisco, TX", "USA", "North America", "Varies", "", "Hospitality, healthcare, technology, education", 2, "", "", "Education listed among investment areas", D, S_FOL),
    ("Morales Capital Partners", "Single family office", "Coral Gables, FL", "USA", "North America", "Venture, growth, buyout", "", "Healthcare, financial services, education technology, consumer", 4, "", "", "Edtech named as a focus area", D, S_FOL),
    ("Beemok Capital", "Single family office", "Charleston, SC", "USA", "North America", "Varies", "", "Wellness, mental health, education", 3, "", "", "Education listed among focus areas", D, S_FOL),
    ("Tao Capital Partners (Pritzker family)", "Single family office", "San Francisco", "USA", "North America", "Early-stage VC to later stage", "", "Sustainability, mobility, healthcare, education, consumer tech", 4, "", "", "Early-stage venture incl. education", D, S_FOL),
    ("Kwanza Jones & Jose E. Feliciano Initiative", "Single family office", "Los Angeles", "USA", "North America", "Private markets + grants", "", "Education, entrepreneurship, equity, empowerment", 4, "", "", "Invests in education and entrepreneurship", D, S_FOL),
    ("Redbadge Pacific", "Multi-family office", "King of Prussia, PA", "USA", "North America", "VC, PE", "", "ICT, healthcare, education; Korea and SE Asia", 3, "", "", "Education listed among VC sectors", D, S_FOL),
    ("Gelman Brothers Family Investment Office", "Single family office", "Los Angeles", "USA", "North America", "Venture, micro-cap PE", "", "Education, IT, software", 3, "", "", "Founder-exit family office investing in education", D, S_FOL),
    ("Floreat Park (Carson family)", "Single family office", "Bethesda, MD", "USA", "North America", "Direct and fund investments", "", "Education, financial literacy, workforce development", 4, "", "", "Supports education and workforce development", D, S_FOL),
    ("Aceana Group", "Single family office", "Key Biscayne, FL", "USA", "North America", "VC, PE, co-invest", "", "Technology, AI, deep tech", 2, "", "", "Tech-focused family office in education-tagged list", D, S_FOL),
    ("LI Family Office", "Single family office", "Washington", "USA", "North America", "All stages, global", "", "Sustainable investments incl. education in emerging markets", 3, "", "", "Education listed among sectors", D, S_FOL),
    ("ONE WORLD Investments", "Single family office", "Palo Alto", "USA", "North America", "Early stage direct", "", "Healthcare, climate, education, financial access", 4, "", "", "Direct early-stage investing incl. education", D, S_FOL),
    ("Man Capital (Mansour family)", "Single family office", "London", "UK", "Europe", "Varies", "", "Education, healthcare, technology", 3, "", "", "Education listed first among sectors", D, S_FOL),
    ("Emerald Investment Partners (McIntosh family)", "Single family office", "London", "UK", "Europe", "Public and private", "", "Real estate, healthcare, biotech, education", 2, "", "", "Education listed among interests", D, S_FOL),
    ("Skip Capital", "Single family office", "Sydney", "Australia", "Oceania", "Early stage to pre-IPO", "", "Technology, health tech, software", 2, "", "", "Tech venture family office in education-tagged list", D, S_FOL),
    ("Sandbar Investments (Smorgon family)", "Single family office", "Sydney", "Australia", "Oceania", "VC, PE", "", "Media, education, food, manufacturing", 2, "", "", "Education listed among sectors", D, S_FOL),
    ("ZBAI Family Office", "Single family office", "Gold Coast, QLD", "Australia", "Oceania", "Direct + funds", "", "Healthcare, education, technology", 3, "", "", "Education listed among sectors", D, S_FOL),
    ("Al Faisal Holding (Al Thani family)", "Single family office", "Doha", "Qatar", "Middle East", "Operating + investing", "", "Education among operating sectors", 2, "", "", "Education listed among sectors", D, S_FOL),
    ("CoastCap Group", "Single family office", "Vienna", "Austria", "Europe", "Seed, growth", "", "Automation, technology, applied science", 2, "", "", "Seed-investing family office in education-tagged list", D, S_FOL),
    ("Hansmann Family Office", "Single family office", "Vienna", "Austria", "Europe", "VC, PE", "", "Consumer, deep tech, enterprise software", 2, "", "", "Backs startups; in education-tagged list", D, S_FOL),
    ("Seed Group", "Single family office (Dubai royal family)", "Dubai", "UAE", "Middle East", "Strategic partnerships", "", "Technology and other sectors", 2, "", "", "In education-tagged list", D, S_FOL),
    ("WAMI Capital (Transworld Group)", "Single family office", "Dubai", "UAE", "Middle East", "Venture", "", "Edtech, fintech, healthtech, gaming", 4, "", "", "Edtech named first among sectors", D, S_FOL),
    ("HFI Global AG", "Single family office", "Lucerne", "Switzerland", "Europe", "PE, private debt", "", "Fintech, edtech, proptech, data analytics", 3, "", "", "Edtech named among sectors", D, S_FOL),
    ("BlueTop Group", "Single family office", "Hong Kong", "Hong Kong", "Asia", "Varies", "", "Education services, property, manufacturing", 2, "", "", "Operates education services", D, S_FOL),
    ("Odyssey 44 (Kusik family)", "Single family office", "Prague", "Czech Republic", "Europe", "Varies", "", "Education and real estate", 3, "", "", "Education a stated focus", D, S_FOL),
    ("Lionrock Capital", "Single family office", "Singapore", "Singapore", "Asia", "Private businesses + funds", "", "Education and healthcare in emerging Asia", 3, "", "", "Education a stated focus", D, S_FOL),
    ("Blink C.V.", "Single family office (impact)", "Amsterdam", "Netherlands", "Europe", "Funds + selected businesses", "", "Economic empowerment, inequality, education", 3, "", "", "Impact family office incl. education", D, S_FOL),

    # newcurrent.substack.com - edtech-credentialed names on the 2026 Seed 100
    ("Lars Fjeldsoe-Nielsen (Owl Ventures)", "Investor (GP)", "London / San Francisco", "USA", "Global", "Seed to growth", "", "Global education investments", 5, "", "https://owlvc.com", "Joined Owl as GP in 2025; #78 on 2026 Seed 100", D, S_SUB),
    ("Chi-Hua Chien (Goodwater Capital)", "Investor (GP)", "Burlingame, CA", "USA", "North America", "Seed to Series A", "", "Education among seven core 'human utility' sectors", 4, "Ello", "https://www.goodwatercap.com", "Led Goodwater's $15M Series A in Ello (AI reading coach)", D, S_SUB),
    ("Gokul Rajaram", "Angel", "San Francisco", "USA", "North America", "Seed", "", "Edtech a listed sector", 4, "EduFire, Learneo (Course Hero)", "", "#20 on 2026 Seed 100", D, S_SUB),
    ("Homebrew (Hunter Walk & Satya Patel)", "VC - seed", "San Francisco", "USA", "North America", "Seed", "", "'New Work' thesis: how people learn and work", 4, "ClassDojo, Ello", "https://homebrew.co", "Returning Series A investor in Ello", D, S_SUB),
    ("Ann Miura-Ko (Floodgate)", "Investor (GP)", "Palo Alto", "USA", "North America", "Pre-seed to Series A", "", "'Mass Cognition': AI expanding human learning", 4, "Thinkful", "https://www.floodgate.com", "#29 on 2026 Seed 100", D, S_SUB),
    ("Ali Partovi (Neo)", "Investor (founder)", "San Francisco", "USA", "North America", "Pre-seed, seed", "", "Backs founders while still in school", 3, "", "https://neo.com", "#19 on 2026 Seed 100", D, S_SUB),
    ("Yun-Fang Juan (Brighter Capital)", "Investor", "San Francisco", "USA", "North America", "Seed", "", "College access", 3, "Empowerly", "", "#60 on 2026 Seed 100", D, S_SUB),
    ("Aileen Lee (Cowboy Ventures)", "Investor (GP)", "Palo Alto", "USA", "North America", "Seed, Series A", "", "Employer-sponsored learning", 4, "Guild", "https://www.cowboy.vc", "#100 on 2026 Seed 100", D, S_SUB),
    ("Micah Rosenbloom (Founder Collective)", "Investor (GP)", "Boston", "USA", "North America", "Seed", "", "Early childhood and consumer learning", 4, "Lovevery, uLesson", "https://www.foundercollective.com", "#71 on 2026 Seed 100", D, S_SUB),
    ("Microsoft M12", "Corporate VC", "Seattle", "USA", "North America", "Series A+", "$1M-$10M", "AI-in-education infrastructure", 4, "Cloudforce", "https://m12.vc", "Co-led $10M Cloudforce Series A with Owl (Jan 2026)", D, S_SUB),

    # ellty.com - edtech, higher-ed and e-learning investor articles
    ("Bonsal Capital", "VC - edtech impact", "Baltimore", "USA", "North America", "Seed, Series A", "", "K-12, higher ed, workforce learning", 4, "", "https://www.bonsalcapital.com", "", D, S_ELL1),
    ("Runa Capital", "VC - multi-stage", "Luxembourg / San Francisco", "Luxembourg", "Europe", "Seed to Series B", "$1M-$5M", "B2B SaaS, edtech, deep tech", 3, "", "https://runacap.com", "", D, S_ELL1),
    ("Leeds Illuminate", "Growth investor - education & work", "New York", "USA", "North America", "Series A to growth", "", "Workforce development, adult learning", 4, "", "https://www.leedsilluminate.com", "", D, S_ELL1),
    ("Urban Innovation Fund", "VC - seed", "San Francisco", "USA", "North America", "Pre-seed to Series A", "", "Urban tech incl. education", 3, "", "https://www.urbaninnovationfund.com", "", D, S_ELL1),
    ("Hoxton Ventures", "VC - early stage", "London", "UK", "Europe", "Seed, Series A", "", "Software incl. edtech", 2, "", "https://www.hoxtonventures.com", "", D, S_ELL1),
    ("RTP Global", "VC - early stage", "London / NYC", "UK", "Global", "Seed to Series B", "", "Tech incl. education", 2, "", "https://rtp.vc", "", D, S_ELL1),
    ("Bessemer Venture Partners", "VC - multi-stage", "San Francisco", "USA", "North America", "Seed to growth", "", "Generalist with edtech portfolio", 2, "", "https://www.bvp.com", "", D, S_ELL1),
    ("Index Ventures", "VC - multi-stage", "London / San Francisco", "UK", "Global", "Seed to growth", "", "Generalist with edtech portfolio", 2, "", "https://www.indexventures.com", "", D, S_ELL1),
    ("A-Street", "Investor - K-12", "Boston", "USA", "North America", "Series A to growth", "", "PreK-12 education technology", 3, "", "https://astreet.com", "", D, S_ELL1),
    ("Flyer One Ventures", "VC - early stage", "Kyiv / Prague", "Ukraine", "Europe", "Pre-seed to Series A", "", "Edtech among focus areas", 3, "", "https://flyerone.vc", "", D, S_ELL1),
    ("Kaplan (corporate)", "Corporate / strategic", "New York", "USA", "North America", "Seed, Series A, strategic", "", "Test prep, degree alternatives, tutoring", 3, "", "https://www.kaplan.com", "", D, S_ELL2),
    ("Daphni", "VC - early stage", "Paris", "France", "Europe", "Series A to C", "", "Bootcamps, online degrees, corporate training", 3, "OpenClassrooms, 360Learning", "https://www.daphni.com", "", D, S_ELL2),
    ("Salesforce Ventures", "Corporate VC", "San Francisco", "USA", "North America", "Series B to growth", "$10M+", "Workforce platforms, career services, corporate learning", 2, "Handshake, Degreed", "https://www.salesforceventures.com", "", D, S_ELL2),
    ("Novak Biddle Venture Partners", "VC", "Washington DC", "USA", "North America", "Seed to Series B", "", "Continuing education, professional development, certification", 3, "", "", "", D, S_ELL2),
    ("Female Founders Fund", "VC - seed", "New York", "USA", "North America", "Pre-seed to Series A", "", "Women-led companies incl. student wellbeing", 2, "", "https://femalefounders.fund", "", D, S_ELL2),
    ("Eight Roads Ventures", "VC - growth", "London", "UK", "Global", "Series A to growth", "$5M+", "Online degrees, bootcamps, workforce upskilling", 3, "Great Learning, upGrad", "https://eightroads.com", "", D, S_ELL2),
    ("K Street Capital", "VC - pre-seed/seed", "Washington DC", "USA", "North America", "Pre-seed, seed", "", "Education technology", 3, "", "", "", D, S_ELL3),
    ("EduLab Capital", "VC - seed", "Boston / Tokyo", "USA", "Global", "Seed", "", "Cross-border learning, assessment, AI education", 4, "", "", "", D, S_ELL3),
    ("Ufi VocTech Trust (Ufi Ventures)", "Impact investor - vocational skills", "London", "UK", "Europe", "Pre-seed, seed + grants", "", "Adult learning, upskilling, vocational training", 5, "", "https://www.ufi.co.uk", "Second fund launched late 2024", D, S_ELL3),

    # pitchkit.net - edtech-tagged investors (health/biotech mis-tags skipped)
    ("Acton Capital", "VC", "Munich", "Germany", "Europe", "Series A, Series B", "", "Edtech, fintech, logistics", 2, "", "https://www.actoncapital.com", "Last deal Nov 2026", D, S_PK),
    ("Nordic Impact Funds", "Impact VC", "Denmark", "Denmark", "Europe", "Pre-seed, seed", "", "Cleantech, edtech, healthtech", 3, "", "", "Last deal Oct 2026", D, S_PK),
    ("Algebra Ventures", "VC", "Cairo", "Egypt", "Africa", "Seed, Series A", "", "Fintech, SaaS, healthtech, edtech", 2, "", "https://www.algebraventures.com", "Last deal Jun 2026", D, S_PK),
    ("Holtzbrinck Digital", "Corporate VC", "Munich", "Germany", "Europe", "Seed, Series A", "", "Consumer, edtech, marketplaces", 3, "", "", "", D, S_PK),
    ("Nordic Makers", "VC - angel collective", "Copenhagen", "Denmark", "Europe", "Pre-seed, seed", "", "SaaS, enterprise, AI", 2, "", "https://www.nordicmakers.vc", "", D, S_PK),
    ("Savannah Fund", "VC - seed", "Nairobi", "Kenya", "Africa", "Pre-seed, seed", "", "Agritech, fintech, edtech in East Africa", 3, "", "", "New fund 2025", D, S_PK),
    ("VAR Ventures", "VC - seed", "Copenhagen", "Denmark", "Europe", "Pre-seed, seed", "", "Agritech, edtech, energy", 2, "", "", "", D, S_PK),
    ("Venturra Capital", "VC", "Jakarta", "Indonesia", "Asia", "Seed, Series A", "", "SEA tech incl. edtech", 2, "", "", "New fund 2024", D, S_PK),
    ("Yamaha Music Innovation Fund", "Corporate VC", "Japan", "Japan", "Asia", "Seed+", "", "AI, edtech, music hardware", 2, "", "", "New fund 2025", D, S_PK),
    ("Lightrock", "Impact growth investor", "London / Zurich", "UK", "Global", "Growth", "$10M+", "Emerging-market impact incl. education", 2, "", "https://www.lightrock.com", "", D, S_PK),
    ("Norrsken22", "VC - Africa growth", "Stockholm / Africa", "Sweden", "Africa", "Series A+", "", "African tech incl. edtech", 2, "", "https://www.norrsken22.com", "", D, S_PK),
    ("Norrsken Foundation / Norrsken VC", "Impact VC", "Stockholm", "Sweden", "Europe", "Seed, Series A", "", "Impact tech incl. education", 3, "", "https://www.norrsken.org", "", D, S_PK),
    ("Future Africa", "VC - seed", "Lagos", "Nigeria", "Africa", "Pre-seed, seed", "", "African tech incl. edtech", 2, "", "https://www.future.africa", "", D, S_PK),
    ("Seedstars", "VC / accelerator", "Geneva", "Switzerland", "Global", "Pre-seed, seed", "", "Emerging-market startups incl. edtech", 2, "", "https://www.seedstars.com", "", D, S_PK),
    ("Samaipata", "VC - seed", "Madrid / London", "Spain", "Europe", "Seed", "", "Marketplaces and platforms incl. learning", 2, "", "https://www.samaipata.vc", "", D, S_PK),
    ("Blenheim Chalcot", "Venture builder", "London", "UK", "Europe", "Venture building", "", "Has built edtech businesses", 2, "", "https://www.blenheimchalcot.com", "", D, S_PK),
    ("Bridges Fund Management", "Impact investor", "London", "UK", "Europe", "Growth", "", "Sustainable and impact growth incl. education", 2, "", "https://www.bridgesfundmanagement.com", "", D, S_PK),
    ("Backstage Capital", "VC - pre-seed", "Los Angeles", "USA", "North America", "Pre-seed", "$25K-$100K", "Underrepresented founders", 2, "", "https://backstagecapital.com", "", D, S_PK),
]

# Non-dilutive money and pitch competitions (from the Substack map).
COMPETITIONS = [
    ("IES / Dept. of Education SBIR", "Federal grant", "Phase I up to $250K, Phase II up to $1M", "26 edtech awards in 2025; FY2026 deadline 29 Jun 2026", "https://ies.ed.gov/sbir/"),
    ("NewSchools Venture Fund grants", "Open-call grant", "$150K-$250K unrestricted", "Early-stage K-12; rolling review", "https://www.newschools.org"),
    ("Jacobs Foundation LEIF", "Fund programme", "CHF 40M programme", "Bridges research and edtech investment", "https://jacobsfoundation.org"),
    ("Chan Zuckerberg Initiative - Learning Commons", "Relationship-based funder", "Varies", "AI-in-education infrastructure", "https://chanzuckerberg.com"),
    ("Overdeck Family Foundation", "Relationship-based funder", "$75M+ edtech grants in 2025", "Literacy, math, AI tutoring with evidence", "https://overdeck.org"),
    ("GSV Cup (ASU+GSV Summit)", "Pitch competition", "Visibility to specialist VCs", "50 picked from 3,000 nominations (Apr 2026)", "https://www.asugsvsummit.com"),
    ("EdTech Week Shark Tank", "Pitch competition", "Up to $250K pledged", "NYC, October; under $10M raised/revenue", "https://www.edtechweek.com"),
    ("GESAwards (Global EdTech Startup Awards)", "Pitch competition", "Global finals at Bett London", "January; 9,000+ startups have competed", "https://www.gesawards.org"),
    ("SXSW EDU Launch", "Pitch competition", "Awards + press", "Austin, March", "https://www.sxswedu.com"),
    ("LearnLaunch Breakthrough to Scale", "Accelerator", "$50K initial check", "Boston, May cohort", "https://learnlaunch.org"),
]

# Pitch tracker columns appended to every row so the sheet doubles as a CRM.
TRACKER = ["Warm intro path", "Owner", "Status", "Last contact", "Next step", "Notes"]


SHZ = "Directory: Shizune deal data (Dec 2026)"
REGIONS = {
    "North America": {"United States", "USA", "Canada", "Mexico"},
    "Latin America": {"Bahamas", "Puerto Rico", "Panama", "Bermuda", "Cayman Islands", "Brazil", "Argentina", "Chile", "Colombia", "Peru", "Ecuador", "Uruguay", "Costa Rica"},
    "Middle East": {"Iran", "Palestinian Territory", "UAE", "Saudi Arabia", "Qatar", "Bahrain", "Kuwait", "Israel", "Turkey", "Jordan", "Lebanon", "Oman"},
    "Africa": {"Mauritius", "Senegal", "Nigeria", "Kenya", "South Africa", "Egypt", "Rwanda", "Ghana", "Ethiopia", "Cameroon", "Morocco", "Tunisia"},
    "Asia": {"India", "China", "Singapore", "Japan", "South Korea", "Hong Kong", "Indonesia", "Malaysia", "Vietnam", "Thailand", "Philippines", "Taiwan", "Pakistan", "Bangladesh", "Sri Lanka", "Myanmar", "Kazakhstan", "Uzbekistan", "Turkmenistan", "North Korea", "Nepal", "Cambodia"},
    "Oceania": {"Australia", "New Zealand"},
}
# Shizune spellings of investors already in the curated rows.
ALIASES = {"emergevc": "emergeeducation", "newenterpriseassociates": "nea",
           "peakxvpartners": "peakxvpartnersexsequoiaindiasea"}


def norm(name):
    return re.sub(r"[^a-z0-9]", "", name.lower())


def region_of(country):
    for reg, names in REGIONS.items():
        if country in names:
            return reg
    return "Europe" if country else ""


PEOPLE_TAGS = re.compile(r"edtech|education|learning|training|social|impact|non ?profit|human resources|recruit|"
                         r"employment|career|children|community|women|youth|developing countries|software|saas|"
                         r"artificial intelligence|machine learning|apps|internet|information technology|consumer|"
                         r"mobile|media|marketplace|content", re.I)


def shizune_rows(curated_keys):
    """Rows from shizune_import.csv, plus signals for investors already curated."""
    path = os.path.join(HERE, "shizune_import.csv")
    if not os.path.exists(path):
        return [], {}
    rows, signals = [], {}
    for r in csv.DictReader(open(path, encoding="utf-8")):
        deals, recent = int(r["deals"] or 0), int(r["recent_deals"] or 0)
        impact, impact_recent = int(r.get("impact_deals") or 0), int(r.get("impact_recent") or 0)
        parts = []
        if deals:
            parts.append(f"{deals} education/edtech deals" + (f", {recent} in last 12 months" if recent else ""))
        if impact:
            parts.append(f"{impact} impact deals" + (f", {impact_recent} in last 12 months" if impact_recent else ""))
        signal = "; ".join(parts)
        if not deals and not PEOPLE_TAGS.search(r["tags"]):
            continue  # impact investor outside learning, people, social or software themes
        key = ALIASES.get(norm(r["name"]), norm(r["name"]))
        if key in curated_keys:
            signals[key] = signal
            continue
        angel_list = "angel" in r["lists"]
        if r["kind"] == "Person":
            kind = "Angel"
        elif angel_list:
            kind = "Angel group / investor (angel list)"
        else:
            kind = "VC / investor"
        if deals:
            score = (4 if deals >= 40 else 3 if deals >= 10 else 2) + (recent >= 5)
        else:  # impact-only investors: no education deals on record
            score = 3 if impact >= 40 or impact_recent >= 5 else 2
        markets = sorted({s.replace("edtech-angel-investors-", "angels: ").replace("edtech-investors-", "edtech: ").replace("education-investors-", "education: ").replace("education-vc-funds-", "education VCs: ").replace("recruiting-investors-", "recruiting: ").replace("social-impact-angel-investors-", "impact angels: ").replace("social-impact-investors-", "social impact: ").replace("impact-investors-", "impact: ").replace("-", " ")
                          for s in r["lists"].split()})
        thesis = r["tags"] + (f" | Shizune lists: {', '.join(markets[:6])}" if markets else "")
        rows.append((r["name"], kind, r["city"], r["country"], region_of(r["country"]), r["stages"],
                     f"Round size {r['typical_round']}" if r["typical_round"] else "", thesis, min(score, 5), "", r["url"], signal, SHZ, r["source"]))
    return rows, signals


LEGAL = re.compile(r"\b(llc|inc|ltd|limited|sa|as|ag|ab|lp|gmbh|pte|pty|co|kg|sas|the|company)\b\.?", re.I)


def base_key(name):
    """Name key that ignores legal suffixes and bracketed notes, for de-duplicating sources."""
    return norm(LEGAL.sub("", re.sub(r"\(.*?\)", "", name)))


def familyoffice_rows(taken):
    """Rows from familyoffice_import.csv that are not already on the list."""
    path = os.path.join(HERE, "familyoffice_import.csv")
    if not os.path.exists(path):
        return []
    rows = []
    for r in csv.DictReader(open(path, encoding="utf-8")):
        k = base_key(r["name"])
        if any(k == t or (len(k) > 6 and (t.startswith(k) or k.startswith(t))) for t in taken):
            continue
        taken.add(k)
        lists = r["lists"].split()
        src = ("https://familyofficelist.com/lists/family-offices-investing-in-"
               + (lists[0] if lists[0] != "p2" else "education") + "/")
        rows.append((r["name"], r["type"], r["city"], r["country"], region_of(r["country"]),
                     "Direct investments", "", f"{r['desc']} Tags: {r['tags']}", int(r["score"]), "", "",
                     "Listed by familyofficelist.com under: " + ", ".join(l if l != "p2" else "education" for l in lists),
                     D, src))
    return rows


# ---------- Check-size tiers ----------
CHECK_TIERS = [
    ("Small", "$5K-$100K",
     "Individual angels, angel-group members, crowdfunding, accelerators",
     "A slice of a pre-seed round, usually on a SAFE or convertible note. Several small cheques add up to one round.",
     "A believable founder, a clear problem, a demo; ideally a lead investor already committed.",
     "Days to a few weeks"),
    ("Medium", "$100K-$1M",
     "Pre-seed/seed funds, micro-VCs, syndicates, family offices' direct deals, angel groups investing together, grants",
     "Leads or anchors a pre-seed, or fills a big part of a seed round.",
     "A working product with early users, pilots or first revenue, and good learning/engagement numbers.",
     "2-8 weeks"),
    ("Big", "$1M+ (seed lead $1-5M; Series A $5-20M; growth $20M+)",
     "Specialist VCs leading rounds, multi-stage funds, corporate VCs, large family offices",
     "Leads the round, sets the terms, usually takes a board seat.",
     "Real revenue (often $1M+ a year by Series A) or hard learner/job-outcome data, and repeatable growth.",
     "1-3 months of partner meetings and diligence"),
]
TIER_ORDER = ["Small", "Medium", "Big"]
MONEY = re.compile(r"\$(\d+(?:\.\d+)?)\s*([KkMm])")


def tier_of(amount):
    return "Small" if amount <= 100e3 else "Medium" if amount <= 1e6 else "Big"


def span(lo, hi):
    return lo if lo == hi else f"{lo}-{hi}"


def check_tier(r):
    """(tier, basis) from a stated cheque size, else inferred from investor type and stages."""
    name, kind, check, stages = r[0], r[1].lower(), r[6], r[5].lower()
    if check and not check.startswith("Round size"):
        amounts = [float(n) * (1e3 if u.lower() == "k" else 1e6) for n, u in MONEY.findall(check)]
        if amounts:
            return span(tier_of(min(amounts)), tier_of(max(amounts))), f"Stated cheque size: {check}"
    if any(w in kind for w in ("angel network", "angel group", "angel community", "angel syndicate",
                                "platform", "crowdfunding", "directory", "federation")):
        return "Small-Medium", "Inferred: pooled angel money; each member writes small cheques"
    if "angel" in kind and "list" not in kind:
        return "Small", "Inferred: individual angel"
    if "accelerator" in kind or "programme" in kind or "venture builder" in kind:
        return "Small", "Inferred: accelerator / programme cheque"
    if "family office" in kind or "family-office" in kind or "family investment" in kind:
        return "Medium-Big", "Inferred: family offices usually write $250K-$2M direct cheques"
    if any(w in kind for w in ("foundation", "philanthrop", "grant", "nonprofit")):
        return "Medium", "Inferred: grants / programme-related investments, usually $100K-$1M"
    if "corporate" in kind or "strategic" in kind:
        return "Big", "Inferred: corporate investors usually join Series A or later"
    if "angel list" in kind:
        return "Small-Medium", "Inferred: appears on angel lists"
    first = stages.split(",")[0].strip() if stages else ""
    if first in ("pre-seed", "seed", "angel", "convertible note", "grant", "non-equity assistance") or "pre-seed" in stages:
        return ("Medium-Big" if "series a" in stages and first == "seed" else "Medium"), "Inferred from stage focus: " + r[5]
    if first:
        return "Big", "Inferred from stage focus: " + r[5]
    return "Medium", "Inferred: no stage data"


# Hand-written "easy yes" notes for the best-known targets.
EASY = {
    "Reach Capital": "AI-native products for learning, health or work at pre-seed to Series A. Leads $1-5M seeds when learner/user growth is fast. Fresh $265M Fund V (Aug 2026), so actively deploying.",
    "Owl Ventures": "Education companies with real revenue: leads $5M+ Series A/B, seed for standout teams. Currently backing AI learning infrastructure and workforce (co-led Cloudforce Series A, Jan 2026).",
    "Learn Capital": "Lifelong learning, workforce skills and human-capital platforms with traction. $3-25M cheques, so best from late seed / Series A.",
    "GSV Ventures": "'Pre-K to Gray' learning across a whole lifetime, seed to Series B ($1-10M). A GSV Cup placement is the warmest way in.",
    "Emerge Education": "First cheque ($250K-$2M) into UK/European learning, careers and AI-at-work tools, ideally with early B2B pilots.",
    "Brighteye Ventures": "European 'HumanOS' companies (AI learning, productivity, talent tech). New $72M Fund III (Sep 2026), so deploying $500K-$5M now.",
    "Educapital": "European edtech and future-of-work companies from seed to Series B ($1-8M).",
    "JFF Ventures": "Pre-seed/seed tools that move workers into better jobs (economic mobility), $250K-$2M.",
    "New Markets Venture Partners": "Edtech and workforce companies with measurable outcomes, seed to Series B.",
    "Rethink Education": "Outcome-focused edtech; did 6 deals in 2025 and is raising Fund IV ($150M target).",
    "LearnLaunch Fund + Accelerator": "$50K initial cheque for companies accepted into the Boston Breakthrough to Scale cohort (May).",
    "Ufi VocTech Trust (Ufi Ventures)": "UK adult-skills / vocational tech: GBP 250K first cheque, follow-on up to GBP 1M. Apply through the form; answer within 5 days.",
    "Jean Hammond": "$25K-$100K angel cheques into edtech across the learner lifespan, especially LearnLaunch-network companies.",
    "Emerson Collective": "Education and economic-mobility companies with clear mission fit; can use venture or philanthropic money.",
    "Nexus Family Office": "Workplace AI-skills pre-seed (backed AcademyAI in 2026): the closest match to a lifelong-learning raise.",
    "Panthera Family Office": "Workplace AI-skills pre-seed (backed AcademyAI in 2026): the closest match to a lifelong-learning raise.",
    "Kapor Capital": "Seed companies that close gaps of access and opportunity, $100K-$1M.",
    "Lumina Foundation (Lumina Impact Ventures)": "Learning and credentials after high school, $250K-$2M.",
    "Strada Education Foundation": "Education-to-employment pathways and career mobility, from grants to seed.",
    "Imaginable Futures": "Lifelong learning, learner-parents and economic mobility, $500K-$5M plus grants.",
    "Pearson Ventures": "Strategic: assessment, workforce skills and lifelong-learning products that could plug into Pearson.",
    "Duolingo (strategic)": "Strategic seed in AI and language learning (backed SigIQ.ai in 2025).",
    "Microsoft M12": "AI-in-education infrastructure at Series A (co-led Cloudforce, Jan 2026).",
    "Workday Ventures": "Skills and learning tech that plugs into Workday HR data (Workday bought Sana for $1.1B in Nov 2025).",
    "True Ventures": "AI tutoring and learning seeds (co-led Aristotle's $5M seed, 2026).",
    "Wicklow Capital": "AI tutoring seeds (co-invested in Aristotle's $5M seed, 2026).",
    "Felix Capital": "Consumer AI tutoring at seed (led Medly AI's seed).",
    "Unilazer Ventures (Ronnie Screwvala)": "Upskilling and online higher education in India (Screwvala co-founded upGrad).",
    "NewSchools Venture Fund": "$150K-$250K unrestricted grants for early-stage K-12 learning products.",
    "WGU Labs": "Post-secondary learning and student success tools, with 300K+ WGU students to pilot on.",
}
PROOF = {
    "Small": "a credible founder and, ideally, a lead already in",
    "Medium": "a live product with early users, pilots or first revenue",
    "Big": "real revenue or hard learner/job-outcome data",
}
INSTRUMENT = {
    "Small": "a small cheque into a pre-seed round someone else leads",
    "Medium": "leading or anchoring a pre-seed/seed round",
    "Big": "leading a seed or Series A round",
}
ALL_COUNTRIES = set().union(*REGIONS.values()) | {
    "United Kingdom", "Germany", "France", "Spain", "Sweden", "Italy", "Switzerland", "Poland", "Denmark", "Finland",
    "Austria", "Russian Federation", "Belgium", "Czech Republic", "Norway", "Ireland", "Estonia", "The Netherlands",
    "Netherlands", "Portugal", "Hungary", "Greece", "Bulgaria", "Romania", "Luxembourg", "Europe", "Asia", "Africa"}


def easy_yes(r, tier):
    if r[0] in EASY:
        return EASY[r[0]]
    lo = tier.split("-")[0]
    thesis = r[7].split(" Tags: ")[-1].split(" | ")[0]
    tags = [t.strip() for t in thesis.split(",") if t.strip() and t.strip() not in ALL_COUNTRIES]
    focus = ", ".join(tags[:3]) if len(thesis) > 80 or "," in thesis else thesis
    if len(focus) > 90:
        focus = focus[:87].rsplit(" ", 1)[0] + "..."
    where = f" ({r[3]})" if r[3] else ""
    text = f"{INSTRUMENT[lo][0].upper()}{INSTRUMENT[lo][1:]} in {focus or 'early-stage tech'}{where}. Needs {PROOF[lo]}."
    if r[9] and not r[9].startswith("See "):
        text += f" Already backed {r[9]}: pitch as the next one."
    if "impact deals" in r[11] and "education" not in r[11]:
        text += " Frame lifelong learning as economic mobility / impact."
    return text


OUT_COLUMNS = ["Name", "Investor type", "Fit score (1-5)", "Check size tier", "Easy yes (what they sign fastest)",
               "Typical check (USD)", "Check size basis", "HQ city", "Country", "Region", "Stages", "Thesis fit",
               "Learning/skills portfolio examples", "Website", "Recent signal", "Verification", "Source"]


def out_row(r):
    tier, basis = check_tier(r)
    return [r[0], r[1], r[8], tier, easy_yes(r, tier), r[6], basis, r[2], r[3], r[4], r[5], r[7], r[9], r[10],
            r[11], r[12], r[13]]


def main():
    curated = list(ROWS) + list(DIRECTORY_ROWS)
    keys = {norm(r[0]) for r in curated}
    assert len(keys) == len(curated), "duplicate investor name"
    extra, signals = shizune_rows(keys)
    merged = []
    for r in curated:
        sig = signals.get(norm(r[0]))
        if sig:
            r = r[:11] + ((r[11] + "; " if r[11] else "") + "Shizune: " + sig,) + r[12:]
        merged.append(r)
    taken = {base_key(r[0]) for r in merged + extra}
    fo = familyoffice_rows(taken)
    rows = sorted(merged + extra + fo, key=lambda r: (-r[8], r[1], r[0]))
    out = [out_row(r) for r in rows]

    csv_path = os.path.join(HERE, "lifelong_learning_investors.csv")
    with open(csv_path, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(OUT_COLUMNS)
        w.writerows(out)

    wb = Workbook()
    ws = wb.active
    ws.title = "Investors"
    header = OUT_COLUMNS + TRACKER
    ws.append(header)
    for r in out:
        ws.append(r + [""] * len(TRACKER))
    ref = f"A1:{get_column_letter(len(header))}{len(rows) + 1}"
    table = Table(displayName="Investors", ref=ref)
    table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    ws.add_table(table)
    ws.freeze_panes = "B2"
    widths = [34, 28, 9, 13, 70, 18, 40, 18, 12, 14, 22, 60, 28, 34, 48, 30, 40] + [20] * len(TRACKER)
    for i, wdt in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = wdt
    tracker_fill = PatternFill("solid", fgColor="FFF4CC")
    for row in ws.iter_rows(min_row=2, min_col=5, max_col=5):
        row[0].alignment = Alignment(wrap_text=True, vertical="top")
    for c in range(len(OUT_COLUMNS) + 1, len(header) + 1):
        ws.cell(row=1, column=c).fill = tracker_fill
        ws.cell(row=1, column=c).font = Font(bold=True, color="000000")

    # Summary sheet: counts by type group and region.
    sm = wb.create_sheet("Summary")
    sm.append(["Fit score", "Count"])
    for s in range(5, 0, -1):
        sm.append([s, sum(1 for r in rows if r[8] == s)])
    sm.append([])
    sm.append(["Region", "Count"])
    for reg in sorted({r[4] for r in rows}):
        sm.append([reg, sum(1 for r in rows if r[4] == reg)])
    sm.append([])
    sm.append(["Check size tier", "Count"])
    for t in ("Small", "Small-Medium", "Medium", "Medium-Big", "Big"):
        sm.append([t, sum(1 for r in out if r[3] == t)])
    sm.append([])
    sm.append(["Verification", "Count"])
    for v in (V, K, D, SHZ):
        sm.append([v, sum(1 for r in rows if r[12] == v)])
    sm.append([])
    sm.append(["Total investors", len(rows)])
    for row in sm.iter_rows():
        for c in row:
            if c.value in ("Fit score", "Region", "Check size tier", "Verification", "Total investors"):
                c.font = Font(bold=True)
    sm.column_dimensions["A"].width = 40

    notes = wb.create_sheet("Read me")
    for line in [
        "Lifelong learning & skill progression - investor target list",
        "",
        "Fit score: 5 = thesis is explicitly learning/skills/workforce and active at seed; "
        "4 = strong recent learning deal or adjacent thesis; 3 = generalist with learning deals or a gateway network; "
        "2 = possible but low-probability; 1 = not used.",
        f"'{V}': a 2025-2026 deal, fund close or listing was found in a web search; see Source.",
        f"'{K}': long-standing public record; confirm the fund is still investing before outreach.",
        f"'{D}': from investor directories (familyofficelist.com, ellty.com, pitchkit.net, a Substack edtech map); "
        "directory write-ups can be auto-generated, so check before outreach.",
        f"'{SHZ}': from shizune.co edtech, education, recruiting, impact and social-impact lists (global, by country, "
        "and angels by country). Fit score comes from their education deal count (40+ = 4, 10+ = 3, else 2) plus 1 if 5+ deals "
        "in the last 12 months. Investors with only impact deals score 3 if very active in impact (40+ deals or 5+ in a year), else 2.",
        "Family offices from familyofficelist.com's education, technology, venture-capital and impact lists: kept only offices that "
        "invest directly; wealth managers that just mention venture as an asset class are left out.",
        "Check size tier: Small = $5K-$100K, Medium = $100K-$1M, Big = $1M+ (see the 'Check sizes' sheet). Taken from a stated cheque "
        "size where there is one; otherwise inferred from investor type and stage focus (the 'Check size basis' column says which).",
        "Easy yes: hand-written for ~30 best-known targets; for the rest it is generated from their check tier, stage, focus, "
        "country and past learning deals. It is a guide to the pitch that fits them, not a promise they will invest.",
        "Only organisation-level public information is included - no personal emails or phone numbers. "
        "Approach via the website pitch form, LinkedIn, or a warm intro from a portfolio founder.",
        "Yellow columns are a pitch tracker for your team to fill in.",
        "To scale this to thousands of contacts, export filtered lists (sector = Education / HR tech, "
        "stage = pre-seed/seed, investor type = family office / angel) from Crunchbase, PitchBook, "
        "Dealroom, OpenVC or the Angel Capital Association directory and append them here.",
        "Regenerate: python3 research/investors/build_investor_list.py",
    ]:
        notes.append([line])
    notes.column_dimensions["A"].width = 140
    for row in notes.iter_rows():
        row[0].alignment = Alignment(wrap_text=True)
    notes["A1"].font = Font(bold=True, size=14)

    comp = wb.create_sheet("Grants & competitions")
    comp.append(["Name", "Kind", "Money / prize", "Notes", "Website"])
    for c in COMPETITIONS:
        comp.append(list(c))
    for i, wdt in enumerate([40, 26, 34, 50, 34], 1):
        comp.column_dimensions[get_column_letter(i)].width = wdt
    for c in comp[1]:
        c.font = Font(bold=True)

    cs = wb.create_sheet("Check sizes", 1)
    cs.append(["Tier", "Amount", "Who writes it", "What it buys", "What they need to see", "How fast"])
    for t in CHECK_TIERS:
        cs.append(list(t))
    cs.append([])
    cs.append(["Small-Medium / Medium-Big", "Spans two tiers", "Investors whose cheques range across both (e.g. angel groups, family offices)", "", "", ""])
    cs.append([])
    cs.append(["How a typical pre-seed/seed round fills", "", "", "", "", ""])
    cs.append(["Pre-seed ($250K-$1.5M)", "1 Medium lead + 5-20 Small cheques", "", "", "", ""])
    cs.append(["Seed ($1.5M-$5M)", "1 Big lead + 1-3 Medium + Small angels for network", "", "", "", ""])
    cs.append(["Series A ($5M-$20M)", "1 Big lead, existing investors follow on", "", "", "", ""])
    for i, wdt in enumerate([26, 34, 48, 52, 56, 26], 1):
        cs.column_dimensions[get_column_letter(i)].width = wdt
    for row in cs.iter_rows():
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")
    for c in cs[1]:
        c.font = Font(bold=True)

    # Top-100 contact routes: only emails the firms publish themselves.
    top_path = os.path.join(HERE, "top100_contacts.csv")
    if os.path.exists(top_path):
        top = list(csv.reader(open(top_path, encoding="utf-8")))
        by_name = {r[0]: r for r in out}
        tp = wb.create_sheet("Top 100 contacts", 0)
        for i, r in enumerate(top):
            extra = ["Check size tier", "Easy yes (what they sign fastest)"] if i == 0 else \
                [by_name.get(r[1], [""] * 5)[3], by_name.get(r[1], [""] * 5)[4]]
            tp.append(r[:4] + extra + r[4:])
        tp.freeze_panes = "C2"
        for i, wdt in enumerate([6, 34, 26, 8, 13, 60, 30, 40, 34, 44, 40, 44, 14, 30, 60], 1):
            tp.column_dimensions[get_column_letter(i)].width = wdt
        for c in tp[1]:
            c.font = Font(bold=True)

    xlsx_path = os.path.join(HERE, "lifelong_learning_investors.xlsx")
    wb.save(xlsx_path)
    print(f"{len(rows)} investors -> {csv_path}, {xlsx_path}")


if __name__ == "__main__":
    main()
