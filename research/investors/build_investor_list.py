"""Build the lifelong-learning / skills investor target list (CSV + XLSX).

Run: python3 research/investors/build_investor_list.py
Only public, organisation-level information is recorded. No personal emails or
phone numbers: approach routes point to websites, pitch forms or warm intros.
"""
import csv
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
    ("Reach Capital", "VC - edtech/workforce specialist", "San Francisco", "USA", "North America", "Pre-seed to Series B", "$500K-$5M", "AI for learning, health and work; lifelong learning", 5, "Outschool", "https://www.reachcap.com", "Closed $265M Fund V (Aug 2026) for AI startups in learning, health and work", V, S_REACH),
    ("Owl Ventures", "VC - edtech specialist", "San Francisco", "USA", "North America", "Pre-seed to pre-IPO", "$1M-$50M+", "Full-spectrum education: K12, higher ed, workforce", 5, "See owlvc.com portfolio", "https://owlvc.com", "Led rounds incl. a 2025 seed", V, S_NMP),
    ("Learn Capital", "VC - edtech specialist", "San Francisco", "USA", "North America", "Seed to growth", "$3M-$25M", "Human capital development, lifelong learning, workforce training", 5, "Udemy, Edmodo", "https://www.learncapital.com", "Symba seed (2025) listed in directories", V, S_FUNDR),
    ("GSV Ventures", "VC - edtech specialist", "Chicago / San Francisco", "USA", "North America", "Seed to Series B", "$1M-$10M", "Pre-K to Gray: learning across the lifespan", 5, "ClassDojo, Degreed", "https://gsv.ventures", "Frequently named top edtech investor in 2026 lists", V, S_PEONY),
    ("Emerge Education", "VC - edtech/future of work", "London", "UK", "Europe", "Pre-seed, seed", "$250K-$2M", "Human capital development: consumer learning, careers, AI at work", 5, "See emerge.education portfolio", "https://emerge.education", "~$75M pre-seed fund for human capital development", V, S_VEST),
    ("Brighteye Ventures", "VC - edtech/'HumanOS'", "Brussels / Paris", "Belgium", "Europe", "Pre-seed to Series A", "$500K-$5M", "AI learning, productivity, talent tech, labour infrastructure", 5, "See brighteyevc.com portfolio", "https://www.brighteyevc.com", "Fund III first close $72M (Sep 2026), thesis widened to 'HumanOS'", V, S_BRIGHT),
    ("Educapital", "VC - edtech/future of work", "Paris", "France", "Europe", "Seed to Series B", "$1M-$8M", "Edtech and future of work", 5, "See educapital.fr", "https://www.educapital.fr", "Most equity rounds in one 2025 research set", V, S_NMP),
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

# Pitch tracker columns appended to every row so the sheet doubles as a CRM.
TRACKER = ["Warm intro path", "Owner", "Status", "Last contact", "Next step", "Notes"]


def main():
    rows = sorted(ROWS, key=lambda r: (-r[8], r[1], r[0]))
    assert len({r[0] for r in rows}) == len(rows), "duplicate investor name"

    csv_path = os.path.join(HERE, "lifelong_learning_investors.csv")
    with open(csv_path, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(COLUMNS)
        w.writerows(rows)

    wb = Workbook()
    ws = wb.active
    ws.title = "Investors"
    header = COLUMNS + TRACKER
    ws.append(header)
    for r in rows:
        ws.append(list(r) + [""] * len(TRACKER))
    ref = f"A1:{get_column_letter(len(header))}{len(rows) + 1}"
    table = Table(displayName="Investors", ref=ref)
    table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    ws.add_table(table)
    ws.freeze_panes = "B2"
    widths = [34, 30, 20, 12, 14, 22, 18, 48, 10, 28, 40, 48, 26, 40] + [20] * len(TRACKER)
    for i, wdt in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = wdt
    tracker_fill = PatternFill("solid", fgColor="FFF4CC")
    for c in range(len(COLUMNS) + 1, len(header) + 1):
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
    sm.append(["Verification", "Count"])
    for v in (V, K):
        sm.append([v, sum(1 for r in rows if r[12] == v)])
    sm.append([])
    sm.append(["Total investors", len(rows)])
    for row in sm.iter_rows():
        for c in row:
            if c.value in ("Fit score", "Region", "Verification", "Total investors"):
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

    xlsx_path = os.path.join(HERE, "lifelong_learning_investors.xlsx")
    wb.save(xlsx_path)
    print(f"{len(rows)} investors -> {csv_path}, {xlsx_path}")


if __name__ == "__main__":
    main()
