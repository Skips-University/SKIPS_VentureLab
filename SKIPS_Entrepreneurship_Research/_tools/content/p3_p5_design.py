"""Assemble Phase 2 analysis, Phase 3 curriculum, Phase 4 venture models and Phase 5 formats into _data JSON.
All design content is labelled 'Recommendation'. Facts cite sources already in _data.
Run: python _tools/content/p3_p5_design.py"""
import json, pathlib, sys
sys.path.insert(0, str(pathlib.Path(__file__).parent))
from p3_units import UNIT, PROGRAMMES

ROOT = pathlib.Path(__file__).resolve().parents[2]
DATA = ROOT / "_data"
def dump(name, obj):
    (DATA / f"{name}.json").write_text(json.dumps(obj, indent=1, ensure_ascii=False), encoding="utf-8")

inst = json.loads((DATA / "institutions.json").read_text(encoding="utf-8"))["records"]
prg = json.loads((DATA / "programmes.json").read_text(encoding="utf-8"))["records"]
LOOK = {r["name"]: (r["id"], r.get("syllabus_url") or r.get("source_url") or r.get("website", "")) for r in inst}
LOOK.update({r["name"]: (r["id"], r.get("sources") or r.get("website", "")) for r in prg})

def bench(names):
    out = []
    for n in names:
        if n.startswith("http"):
            out.append(n); continue
        if n not in LOOK:
            raise SystemExit(f"benchmark not found in data: {n}")
        i, u = LOOK[n]
        out.append(f"{i} {n} – {u}")
    return " | ".join(out)

# ------------------------------------------------------------------ Phase 3: weeks + sessions
weeks, sessions = [], []
for pk, P in PROGRAMMES.items():
    n = 0
    for w, key in enumerate(P["seq"], 1):
        u = UNIT[key]
        label = f"Week {w}"
        if pk == "C":
            label = f"T{(w - 1) // 12 + 1} Week {(w - 1) % 12 + 1}"
        code = f"{P['code']}-{w:02d}"
        weeks.append({"prog": pk, "code": code, "title": u["t"], "module": u["m"], "week": label, "obj": u["obj"],
                      "topics": u["top"], "method": u["meth"], "activity": u["act"], "case": u["case"], "tools": u["tools"],
                      "assignment": u["asg"], "output": u["out"], "criteria": u["crit"], "contact": P["contact"],
                      "self": P["self_"], "bench": bench(u["bench"]), "unit": key})
        for si, s in enumerate((u["s1"], u["s2"]), 1):
            n += 1
            title, expl, ex, exer, grp = s
            sessions.append({"prog": pk, "n": n, "week": label, "title": f"{u['t']} – {title}", "duration": "120 min",
                             "outcome": u["obj"] if si == 1 else f"Produce: {u['out']}",
                             "prep": u["prep"] if si == 1 else "Bring S1 outputs and field evidence.",
                             "explain": expl, "example": ex, "exercise": exer, "group": grp,
                             "assignment": "Complete exercise notes in team evidence log." if si == 1 else u["asg"],
                             "assessment": "Participation + exit ticket (formative)" if si == 1 else u["crit"],
                             "reading": " | ".join(u["read"]), "bench": bench(u["bench"])})

OVERVIEW = {
 "A": [("Programme name", "SKIPS Entrepreneurship Foundation (Programme A)", "Benchmarked on NPTEL 12-week format and Berkeley Learn2Launch"),
       ("Duration", "12 weeks; 2 × 120-min sessions per week (48 contact hours) + ~6 h/week independent work", "NPTEL 12-week courses (INS-039)"),
       ("Objective", "Move from a real problem to a validated business idea and an initial prototype", "Brief Phase 3"),
       ("Eligibility", "Any SKIPS student (MBA, PGDM, B.Tech, other); no coding or business background assumed", "HKUST / Technion open minors"),
       ("Target cohort size", "40–60 students in 10–12 interdisciplinary teams (pilot)", "Recommendation"),
       ("Learning outcomes", "Identify and score opportunities; run 20+ customer interviews per team; size a market; design a business model; build a no-code prototype; pitch with evidence", "Recommendation"),
       ("Credit structure", "≈4 credits (120 notional hours; assumes 30 notional hours per credit – confirm with SKIPS academic council)", "Assumption"),
       ("Delivery mode", "Blended: studio sessions + field work + LMS; one mentor clinic per fortnight", "Recommendation"),
       ("Faculty & mentors", "1 lead faculty, 1 co-faculty (technology), 6–8 external mentors", "Recommendation"),
       ("Capstone", "Validated idea + tested prototype + evidence portfolio", "Recommendation"),
       ("Final presentation / Demo Day", "Week 12 public pitch (3–5 min) with jury scorecard", "Accelerator Demo Day practice"),
       ("Exit outcome", "Best teams invited to Programme B or SKIPS pre-incubation; apply to Gujarat SSIP 2.0 PoC grant", "SSIP 2.0 (₹2.5 lakh PoC)")],
 "B": [("Programme name", "SKIPS Startup & Venture Building (Programme B)", "Benchmarked on UBC Venture Founder (16 weeks) and MIT delta v"),
       ("Duration", "24 weeks; 2 × 120-min sessions per week (96 contact hours) + ~6 h/week team work", "Recommendation"),
       ("Objective", "Tested MVP, first customers and an investor-ready proposition – every team builds something real", "Brief Phase 3"),
       ("Eligibility", "SKIPS students in teams of 3–5; Programme A completion or equivalent validated idea preferred", "Recommendation"),
       ("Target cohort size", "30–50 students (8–10 teams)", "Recommendation"),
       ("Learning outcomes", "All 23 brief topics: foundations → growth; MVP shipped; first paying customer/pilot; 3-year model; investor pitch", "Brief Phase 3 topic list"),
       ("Credit structure", "≈8 credits (240 notional hours) – confirm", "Assumption"),
       ("Delivery mode", "Studio + build labs + mentor board every 6 weeks + live customer work", "CDL objectives model"),
       ("Faculty & mentors", "Programme director, 2 faculty (business, technology), legal/CA experts, 10+ mentors", "Recommendation"),
       ("Capstone", "MVP + customer evidence + financial model + funding roadmap", "Recommendation"),
       ("Final presentation / Demo Day", "Week 24 Demo Day with external investors and incubators (iCreate, i-Hub, IIMA Ventures invited)", "Recommendation"),
       ("Exit outcome", "SKIPS incubation; SSIP/SISFS/NIDHI applications; accelerator applications (NSRCEL, Founder Institute)", "Workbook 02")],
 "C": [("Programme name", "SKIPS Venture Creation (Programme C)", "Benchmarked on Waterloo Enterprise Co-op, Chalmers venture creation, CDL"),
       ("Duration", "3 trimesters × 12 weeks (144 contact hours) + ~11 h/week venture work", "Recommendation"),
       ("Objective", "T1 Discover & Validate → T2 Build & Launch → T3 Grow & Fundraise → Demo Day", "Brief Phase 3"),
       ("Eligibility", "Selected teams (application + interview); open to all disciplines", "Recommendation"),
       ("Target cohort size", "20–30 students (5–7 teams)", "Recommendation"),
       ("Learning outcomes", "Validated venture, live product with users, revenue or pilots, investor-ready materials, applications to accelerators", "Recommendation"),
       ("Credit structure", "≈18 credits (6 per trimester; 540 notional hours) – may substitute internship/project credits (Waterloo Enterprise Co-op model)", "University of Waterloo (INS)"),
       ("Delivery mode", "Studio + venture work + trimester gates + mentor objective reviews", "Creative Destruction Lab"),
       ("Faculty & mentors", "Programme director, 3 faculty, entrepreneur-in-residence, 15+ mentors, investor panel", "Recommendation"),
       ("Capstone", "Operating venture (registered where appropriate) with evidence portfolio", "Recommendation"),
       ("Final presentation / Demo Day", "Annual SKIPS Demo Day; best teams routed to Expand North Star (Dubai) or national competitions", "Dubai Chambers (PTN)"),
       ("Exit outcome", "Incubation at SKIPS / i-Hub / iCreate; accelerator or grant funding; or employment with venture-building skills", "Recommendation")],
}
PATHWAYS = [
 ("Discover (problem, customer, market)", "Everyone interviews customers and builds the evidence log", "Leads market sizing, segmentation and strategy", "Leads interview operations, marketing research and competitor analysis", "Leads technical feasibility and data-driven problem evidence", "Brings domain insight (pharmacy, design, law, agriculture, social sciences) and access to users", "Evidence log + validated problem"),
 ("Model (value, business model, pricing)", "Everyone completes canvases", "Leads business model and pricing strategy", "Leads finance and unit economics", "Estimates build/cost feasibility", "Tests domain regulations and value for users", "Business model with tested assumptions"),
 ("Build (MVP, prototype, pilots)", "Everyone builds with no-code/AI tools", "Product management and prioritisation", "Operations and process design for delivery", "Leads technical build, architecture, QA", "Leads customer pilots in their domain; domain content", "Working MVP + pilot report"),
 ("Market (brand, sales, GTM)", "Everyone sells", "Leads GTM strategy and partnerships", "Leads marketing campaigns and sales pipeline", "Builds analytics and landing pages", "Creative content, community and domain channels", "First customers + GTM plan"),
 ("Finance & legal", "Everyone understands basics of equity and compliance", "Investor strategy, term sheets", "Financial model, compliance, registration", "IP and technical documentation", "Regulatory/ethical review in domain", "Financial model, founder agreement, IP note"),
 ("Grow & fundraise", "Everyone pitches", "Fundraising narrative and investor outreach", "Metrics, reporting and operations scaling", "Product roadmap and scalability", "Impact measurement and domain partnerships", "Pitch deck + funding roadmap + Demo Day"),
]
ASSESS = {  # component: (A, B, C, evidence, assessed by, timing)
 "Problem discovery": (15, 8, 6, "Opportunity memo, problem statement", "Faculty", "A: wk 2–3; B: wk 2–3; C: T1"),
 "Customer interviews": (20, 12, 10, "Interview log (A ≥20/team; B ≥40; C ≥100 per I-Corps standard)", "Faculty + mentor", "Continuous"),
 "Market research": (10, 8, 6, "Market model + beachhead note", "Faculty", "A: wk 5; B: wk 5; C: T1"),
 "Business model development": (15, 10, 8, "BMC/VPC + assumption tests", "Faculty + mentor", "A: wk 6; B: wk 7; C: T1"),
 "MVP development": (0, 15, 14, "MVP demo + build log", "Technical faculty", "B: wk 8–10; C: T2"),
 "Customer pilot validation": (0, 8, 10, "Pilot report: success criteria, baseline vs result, conversion", "Faculty + mentor", "B: wk 10; C: T2"),
 "Prototype demonstration": (15, 8, 6, "Prototype demo", "Faculty + peers", "A: wk 8; B: wk 10; C: T2"),
 "Sales experiments": (0, 10, 12, "Pipeline + commitments (pre-orders, LOIs, pilots)", "Mentor", "B: wk 12; C: T2–T3"),
 "Financial planning": (10, 10, 13, "Financial model + unit economics", "Finance faculty", "A: wk 9; B: wk 13–14; C: T3"),
 "Final pitch": (15, 11, 15, "Demo Day scorecard", "External jury", "Final week"),
}
ASSESS_PROG = {k: [{"component": c, "weight": v[i], "when": v[5], "evidence": v[3], "by": v[4]} for c, v in ASSESS.items() if v[i]]
               for i, k in enumerate("ABC")}
for k in "ABC":
    assert sum(x["weight"] for x in ASSESS_PROG[k]) == 100, k

R4 = lambda e, g, s, n: (e, g, s, n)
RUBRICS = [
 ("Problem discovery", "Problem specificity", 10, "Named customer, context and pain with evidence", "Clear customer and pain, partial evidence", "Generic customer or pain", "Solution-first, no clear problem"),
 ("Problem discovery", "Opportunity scoring", 5, "All factors scored with sources", "Most factors scored", "Scores without evidence", "No scoring"),
 ("Problem discovery", "Workaround analysis", 5, "Current alternatives documented from observation", "Some alternatives listed", "Assumed alternatives", "None"),
 ("Customer interviews", "Volume & diversity", 10, "Target met; ≥3 segments; decision-makers included", "Target met; 1–2 segments", "50–99% of target", "<50% of target"),
 ("Customer interviews", "Question quality", 10, "Past-behaviour, non-leading, no pitching", "Mostly good, few leading questions", "Many hypothetical/leading questions", "Pitching instead of learning"),
 ("Customer interviews", "Synthesis", 10, "Coded pains with frequency and quotes; clear insight", "Coded pains, limited insight", "Raw notes only", "No synthesis"),
 ("Market research", "Sizing method", 10, "Bottom-up with triangulation and sensitivities", "Bottom-up, no triangulation", "Top-down only", "No sizing"),
 ("Market research", "Sources", 5, "Credible, cited, recent", "Cited, mixed quality", "Few sources", "Uncited"),
 ("Market research", "Beachhead logic", 5, "Clear, evidence-based beachhead", "Reasonable choice", "Weak rationale", "No beachhead"),
 ("Business model development", "Fit", 10, "Value proposition clearly solves validated pains", "Mostly fits", "Partial fit", "No link to evidence"),
 ("Business model development", "Revenue logic", 5, "Revenue model tested or benchmarked", "Plausible, untested", "Unclear", "Missing"),
 ("Business model development", "Assumption tests", 5, "3 tests run with results", "Tests designed, 1–2 run", "Tests designed only", "None"),
 ("MVP development", "Functionality", 10, "Core job fully works for real users", "Works with minor gaps", "Partially works", "Non-functional"),
 ("MVP development", "Scope discipline", 5, "Smallest test of riskiest assumption", "Slightly over-scoped", "Over-scoped", "No clear scope"),
 ("MVP development", "Build documentation", 5, "Build log, tools, AI use and checks documented", "Mostly documented", "Sparse", "None"),
 ("Customer pilot validation", "Pilot design", 5, "3+ customers, written success criteria and baseline", "1–2 customers, criteria agreed", "Informal pilot", "None"),
 ("Customer pilot validation", "Value evidence", 10, "Measured improvement vs baseline, incl. failures", "Some measured results", "Anecdotal", "None"),
 ("Customer pilot validation", "Conversion", 5, "Pilot converted to paid / signed contract", "Written intent to pay", "Verbal interest", "None"),
 ("Prototype demonstration", "Demo clarity", 5, "Live demo of core flow", "Recorded demo", "Screens only", "No demo"),
 ("Prototype demonstration", "Link to need", 5, "Demo tied to validated pain", "Partially tied", "Weakly tied", "Not tied"),
 ("Prototype demonstration", "Handling questions", 5, "Confident, evidence-based", "Adequate", "Weak", "Unable"),
 ("Sales experiments", "Pipeline", 5, "30+ prospects tracked with stages", "15–29 tracked", "<15 tracked", "None"),
 ("Sales experiments", "Commitments", 10, "Paid customers or signed paid pilots", "LOIs/pre-orders", "Verbal interest only", "None"),
 ("Sales experiments", "Learning", 5, "Clear insight on objections and pricing", "Some insight", "Little insight", "None"),
 ("Financial planning", "Model mechanics", 10, "Driver-based, error-free, scenarios", "Driver-based, minor errors", "Static/plug numbers", "Missing"),
 ("Financial planning", "Unit economics", 5, "CAC, LTV, CM from real data", "Estimated with rationale", "Guessed", "Missing"),
 ("Financial planning", "Funding need", 5, "Runway and ask justified", "Ask stated with some logic", "Ask without logic", "None"),
 ("Final pitch", "Story & clarity", 10, "Compelling, simple, logical", "Clear", "Some confusion", "Unclear"),
 ("Final pitch", "Evidence & traction", 10, "Strong evidence and metrics", "Some evidence", "Little evidence", "None"),
 ("Final pitch", "Delivery & Q&A", 5, "Confident, on time, strong answers", "Good", "Fair", "Poor"),
]
PEER = [("Contribution", "Completed agreed tasks on time", "1–5", 20), ("Collaboration", "Supported teammates; shared knowledge", "1–5", 15),
        ("Role performance", "Delivered discipline role (MBA/PGDM/B.Tech/domain)", "1–5", 20), ("Customer engagement", "Personally conducted interviews/sales", "1–5", 15),
        ("Reliability", "Attendance and responsiveness", "1–5", 10), ("Mentor rating: coachability", "Acted on feedback (mentor)", "1–5", 10),
        ("Mentor rating: progress", "Objective completion (mentor)", "1–5", 10)]
DEMO = [("Problem & customer", "Clarity and importance of problem; specific customer", 15), ("Evidence", "Interviews, tests, traction", 20),
        ("Solution & demo", "Working product that solves the problem", 15), ("Business model & economics", "Viable revenue and unit economics", 15),
        ("Market & GTM", "Size, beachhead, channels", 10), ("Team", "Capability and balance", 10), ("Pitch & Q&A", "Delivery and answers", 10), ("Ask & next steps", "Clear, realistic", 5)]
assert sum(x[3] for x in PEER) == 100 and sum(x[2] for x in DEMO) == 100

dump("curriculum", {"_note": "Phase 3 – RECOMMENDATION. Generated by _tools/content/p3_p5_design.py from p3_units.py.",
                    "programmes": {k: {"code": v["code"], "name": v["name"]} for k, v in PROGRAMMES.items()},
                    "overview": OVERVIEW, "weeks": weeks, "sessions": sessions, "pathways": PATHWAYS,
                    "assessment": ASSESS_PROG, "framework": [[c, *v] for c, v in ASSESS.items()],
                    "rubrics": RUBRICS, "peer": PEER, "demo": DEMO})

# ------------------------------------------------------------------ Phase 4: interdisciplinary venture models
V = [
 ("SaaS for MSMEs", "MBA + B.Tech", "Small Gujarat manufacturers track orders and inventory on paper/WhatsApp, causing delays and errors", "Owners of 10–100 employee MSMEs (textiles, engineering, chemicals)",
  "Large MSME base in Gujarat with low software adoption", "MBA: customer discovery, pricing, sales | B.Tech: build (no-code → code), integrations | PGDM (optional): operations workflows",
  "WhatsApp-integrated order & stock tracker for one MSME vertical", "Monthly subscription per site", "20 owner interviews; 3 free pilots; convert 1 to paid", "SSIP 2.0 PoC grant → iCreate / i-Hub → Microsoft for Startups", "Paid pilot + SSIP application"),
 ("AI business tool", "PGDM + B.Tech", "Sales teams in SMEs lose leads because follow-ups are manual", "SME sales managers", "AI assistants lower the cost of automation",
  "PGDM: sales process, marketing, finance | B.Tech: AI workflow build, data privacy", "AI follow-up assistant on top of a CRM sheet", "Per-seat SaaS", "Shadow 5 sales teams; measure follow-up rate before/after", "NVIDIA Inception / Google for Startups (later) → TIDE 2.0", "Measured lift in follow-ups in 2 pilots"),
 ("FinTech", "Finance (MBA/PGDM) + Tech", "Students and gig workers struggle to track expenses and build credit history", "Students, first-jobbers, gig workers", "UPI adoption creates transaction data",
  "Finance: product rules, compliance awareness, unit economics | Tech: app/no-code build, data security | Marketing: campus growth", "Budgeting app with UPI statement import (no lending)", "Freemium + partner referrals", "50-user beta; weekly retention", "DIFC FinTech Accelerator (later); NSRCEL Campus Founders", "Retained beta users; regulatory map"),
 ("E-commerce / D2C", "Marketing + Tech", "Local artisans (e.g., Gujarati handicrafts) lack online reach and branding", "Artisans and urban buyers", "D2C and social commerce growth",
  "Marketing: brand, content, performance ads | Tech: storefront, analytics | Operations: fulfilment", "Instagram/Shopify-style storefront for 5 artisans", "Margin on sales", "₹2,000 test campaign; 30 orders", "i-Hub; EO GSEA if revenue", "First 30 orders; CAC measured"),
 ("HealthTech", "Management + Healthcare (pharmacy/allied health)", "Elderly patients miss medication doses after hospital discharge", "Families of elderly patients; clinics", "Ageing population; smartphone adoption",
  "Management: model, partnerships | Healthcare: clinical workflow, safety | Tech: reminder app", "Medication reminder + caregiver alert (non-diagnostic)", "Subscription via clinics", "2 clinic pilots; adherence tracking", "BIRAC-linked incubators (check); IIT Madras-style deep-tech routes later", "Clinic pilot with adherence data"),
 ("Hardware product", "Engineering + Business", "Small workshops lack affordable machine-monitoring to prevent downtime", "Small manufacturing workshops", "Low-cost IoT sensors",
  "Engineering: sensor prototype | Business: pricing, channel, service model | Finance: BOM costing", "Clip-on vibration/temperature sensor with alert", "Device + monthly monitoring fee", "5 workshop installs; downtime logs", "NIDHI-PRAYAS (hardware, ≤ ₹10 lakh) via PRAYAS centre; HAX (long-term)", "Working prototype in 5 sites"),
 ("AgriTech", "Agriculture/Science + Tech", "Farmers get poor prices due to limited market information", "Smallholder farmers, FPOs in Gujarat", "Digital public infrastructure and FPO growth",
  "Domain: farmer research, FPO access | Tech: SMS/WhatsApp price tool | Business: revenue model with FPOs", "WhatsApp price alert for 3 crops via FPO", "FPO subscription / buyer commission", "2 FPO pilots; price realised vs baseline", "SSIP; Village Capital-style impact programmes", "FPO pilot results"),
 ("Consumer product (design-led)", "Design + Business", "Students want affordable, sustainable everyday products", "College students", "Sustainability and D2C trends",
  "Design: product and packaging | Business: sourcing, pricing, sales | Marketing: community launch", "Small batch of 100 units sold on campus and online", "Product sales", "Pre-orders before production", "Sheraa-style student bootcamps; GSEA", "100 units sold profitably"),
 ("Financial automation", "Commerce + Tech", "Small businesses struggle with GST reconciliation and invoicing", "Small traders and accountants", "GST digitisation",
  "Commerce: accounting rules and customer access | Tech: automation build | Marketing: accountant channel", "Invoice-to-GST reconciliation helper for accountants", "Per-client subscription", "10 accountant interviews; 3 pilots", "TIDE 2.0; Microsoft for Startups", "Paid accountant pilots"),
 ("Social impact", "Social sciences + Tech", "Informal workers cannot easily find verified training and jobs nearby", "Informal workers; NGOs; employers", "Skilling demand and mobile access",
  "Social sciences: field research, impact measurement | Tech: matching app | Management: NGO/employer partnerships", "Voice-first job/training finder piloted with one NGO", "Employer fees / CSR grants", "NGO pilot with 100 users; placement outcomes", "Hult Prize campus round; Emergent Ventures India", "Pilot with measured placements"),
 ("EdTech for skills", "Education/Humanities + Tech", "Vernacular-medium students struggle with English interview skills", "Tier-2/3 college students in Gujarat", "AI speech tools",
  "Domain: pedagogy | Tech: AI practice tool | Business: college partnerships", "AI mock-interview practice in Gujarati/English", "B2B2C licences to colleges", "2 college pilots; score improvement", "SSIP; Smart India Hackathon themes", "College pilots"),
 ("Climate & sustainability", "Engineering + Management", "Small textile units waste water and energy", "Textile MSMEs in Ahmedabad/Surat", "Regulatory and cost pressure",
  "Engineering: audit tool | Management: savings model, financing | Finance: ROI", "Energy/water audit + savings tracker", "Audit fee + share of savings", "3 unit audits; verified savings", "IIM Calcutta Innovation Park cleantech fund (later); CDL", "Verified savings case studies"),
]
VENT = [dict(zip(["model", "disciplines", "problem", "customers", "opportunity", "roles", "mvp", "revenue", "validation", "programme", "outcome"], v),
             evidence="Recommendation (illustrative team model; problems to be validated by students)") for v in V]
TEAM = [
 (1, "Registration & skills inventory", "Week 0", "Every student completes a skills/role inventory (strategy, operations, finance, marketing, build, domain) and lists 3 problem interests."),
 (2, "Problem marketplace", "Week 1 S1", "Students and partner organisations (MSMEs, NGOs, hospitals, FPOs) post problems; 60-second problem pitches."),
 (3, "Matching round", "Week 1 S2", "Students rank problems; algorithm/faculty balance teams of 4–5 with ≥3 disciplines and ≥1 builder; no more than 2 from one programme."),
 (4, "Team charter", "Week 1–2", "Roles, decision rules, meeting rhythm, conflict process, exit clause; signed and filed."),
 (5, "Role cards", "Continuous", "Each member owns a discipline role (see Learning Pathways) plus shared customer work."),
 (6, "Fortnightly health check", "Every 2 weeks", "Anonymous peer ratings (workbook 09) flag problems early; faculty mediation if needed."),
 (7, "Re-formation window", "After validation gate", "Teams may pivot, merge or release members after the validation decision (U26)."),
 (8, "Equity & IP clarity", "Before incubation", "Founder agreement with vesting; student-friendly SKIPS IP policy (Phase 7)."),
]
dump("ventures", {"_note": "Phase 4 – RECOMMENDATION.", "models": VENT, "team_formation": TEAM})

# ------------------------------------------------------------------ Phase 2 analysis: YC deep dive, similar programmes, top opportunities
YCD = [
 ("How YC works", "Seed accelerator running batches in San Francisco; founders work with group partners; ends with Demo Day.", "Model SKIPS Programme C on cohort + partner office hours + Demo Day.", "https://ycombinator.com/about", "Verified fact"),
 ("Startup selection criteria", "Team quality and complementarity is the primary signal; ability to explain the idea clearly, fast progress and understanding of users.", "Assess SKIPS teams on progress velocity and user insight, not idea novelty.", "https://www.ycombinator.com/howtoapply.html", "Reasonable interpretation"),
 ("Application process", "Online written application with founder video; YC's essay says applications are taken several times a year (four in the essay).", "Use YC application questions as the template for SKIPS pre-incubation applications (U37).", "https://www.ycombinator.com/apply/", "Verified fact"),
 ("Interview process", "Short, intense partner interview (widely reported ~10 minutes); all co-founders attend.", "Run mock YC-style 10-minute interviews in U38.", "https://ycombinator.com/interviews", "Reasonable interpretation"),
 ("Founder expectations", "Full commitment during batch; in-person programme (visa constraints noted for international founders).", "Advise students on commitment and visa realities before applying.", "https://techcrunch.com/2023/09/19/yc-says-visa-challenges-hampering-participation-of-international-founders", "Verified fact"),
 ("Programme structure", "Sections of 6–10 companies led by group partners; group office hours every two weeks; unlimited 1:1 office hours.", "Adopt section-based mentoring with fortnightly group office hours.", "https://ycombinator.com/about", "Verified fact"),
 ("Mentorship", "Group partners mostly former founders; office hours continue after the batch.", "Recruit founder-mentors; keep alumni office hours open.", "https://ycombinator.com/about", "Verified fact"),
 ("Funding and equity model", "US$500,000 standard deal: $125k for 7% + $375k uncapped MFN SAFE; 4% pro-rata right.", "Teach SAFE mechanics using the YC deal (U20).", "https://www.ycombinator.com/deal", "Verified fact"),
 ("Demo Day", "Founders present to selected investors and press; partners help interpret investor responses.", "Annual SKIPS Demo Day with invited Ahmedabad investors.", "https://ycombinator.com/about", "Verified fact"),
 ("Alumni network", "Bookface platform; community channels; Alumni Demo Day preview.", "Build a SKIPS founder alumni network (WhatsApp/portal).", "https://latent.space/wiki/y-combinator/", "Reasonable interpretation"),
 ("Startup success stories", "YC directory lists 177 India-headquartered companies (Dec 2026); Indian examples include Razorpay (public record).", "Use Indian YC alumni as case guests.", "https://ycombinator.com/companies/location/india", "Verified fact"),
 ("What students should achieve before applying", "A committed (ideally technical + business) founding team; a working product or strong user evidence; measurable progress; clear explanation.", "Programme B/C exit criteria mirror these.", "https://scet.berkeley.edu/how-to-have-an-outstanding-y-combinator-application", "Reasonable interpretation"),
 ("How SKIPS can prepare students for YC applications", "Startup School is free; co-founder matching platform exists.", "Embed Startup School in Programme A/B; YC-style application in U37; mock interviews in U38; target 1–2 applications per year from Programme C.", "https://www.startupschool.org/faq", "Recommendation"),
]
SIMILAR = [
 ("Techstars Accelerators", "Cohort + mentors + Demo Day; investment for equity", "$220k (CEA + uncapped MFN SAFE); city/sector programmes", "Alumni teams with traction", "https://www.techstars.com/investment-terms"),
 ("500 Global Accelerator", "Seed accelerator with investment", "$150k for ~6%; ~4 months; strong emerging-market network", "Alumni with revenue", "https://500.co/founders/flagship"),
 ("Berkeley SkyDeck", "University-linked accelerator with fund", "$200k at ~7.5%; global cohorts", "Top teams", "https://skydeck.berkeley.edu/invest"),
 ("Entrepreneur First", "Selective, early-stage", "Invests in individuals before team/idea; Bengaluru presence", "Technical graduates", "https://www.joinef.com"),
 ("Antler Residency", "Selective, pre-seed", "Team formation inside residency; India AI residency", "Graduates seeking co-founders", "https://www.antler.co/blog/introducing-antlers-ai-residency"),
 ("SOSV programmes", "Investment accelerator", "Deep-tech focus (HAX, IndieBio)", "Hardware/bio teams", "https://sosv.com/legal-faqs"),
 ("Creative Destruction Lab", "Mentor-driven cohort", "Objectives-based, no standard investment; science-based", "Deep-tech teams", "https://creativedestructionlab.com/program/"),
 ("Founder Institute", "Structured cohort", "Online, fee-based, equity pledge; idea stage", "Graduating students", "https://fi.co/faq/overview"),
 ("Hub71 Access Programme", "Cohort with capital", "Relocation to Abu Dhabi; in-kind + SAFE", "Alumni expanding to UAE", "https://www.adsmehub.ae/en/incentive-details/access-programme"),
 ("Flat6Labs", "Seed accelerator with investment", "MENA focus; tickets $50k–500k", "Alumni relocating to MENA", "https://www.zawya.com/en/press-release/companies-news/flat6labs-deploys-10.2mln-in-start-up-funding-to-enrich-abu-dhabi-entrepreneurship-ecosystem-579798"),
]
TOP = [
 ("Student Startup and Innovation Policy (SSIP 2.0)", "A, C, E", "Every SKIPS team can access ₹2.5 lakh PoC grants once SKIPS is an SSIP institution", "Institutional registration", "Register SKIPS under SSIP 2.0; appoint nodal officer", "Director, SKIPS School of Entrepreneurship", "Within 60 days"),
 ("Gujarat Student Startup and Innovation Hub (i-Hub)", "A, D, E", "Ahmedabad-based student incubator – natural next step after SKIPS pre-incubation", "Validated MVP", "MoU discussion + Startup Grow referrals", "Incubation manager", "Within 90 days"),
 ("iCreate", "A, D, E", "Ahmedabad incubator with student bootcamps and PoC funding; NIDHI-PRAYAS route", "Idea to PoC", "Invite to Demo Day; explore bootcamp partnership", "Incubation manager", "Within 90 days"),
 ("CIIE.CO", "B, D, E", "IIM Ahmedabad ecosystem; mentors; accelerators; Dubai link via IIMA Dubai", "Traction", "Mentor and accelerator referral relationship", "Director", "Within 6 months"),
 ("Microsoft for Startups", "A", "Free credits and tools with no funding requirement", "Software team", "Every Programme B team applies in U09", "Faculty (technology)", "Each cohort"),
 ("AWS Activate", "A, D", "Credits; SKIPS incubator could become a provider", "Company website", "Apply; explore provider Org ID", "Incubation manager", "Within 6 months"),
 ("YC Startup School", "A", "Free world-class content + co-founder matching", "None", "Required self-study in Programme A", "Programme faculty", "Each cohort"),
 ("Smart India Hackathon", "A, C", "National competition via internal hackathon", "Student teams", "Run internal SIH round annually", "E-Cell faculty", "Annual (Aug–Dec)"),
 ("Hult Prize", "A, C", "US$1M prize; campus round hosted by university", "Student social ventures", "Host campus round", "E-Cell", "Annual"),
 ("NSRCEL", "A, E", "Campus Founders Programme for student entrepreneurs across India", "Idea/early", "Encourage applications", "Programme faculty", "Each cohort"),
 ("Startup India", "A, D, E", "SISFS ₹20 lakh grants via approved incubators", "DPIIT recognition", "Plan SKIPS incubator eligibility (≥5 incubatees)", "Director", "Year 2"),
 ("NIDHI", "A, E", "PRAYAS up to ₹10 lakh for hardware prototypes", "Prototype-stage hardware", "Refer teams to a PRAYAS centre", "Incubation manager", "Ongoing"),
 ("MeitY TIDE 2.0", "A, E", "₹4–7 lakh for ICT startups via TIDE centres", "ICT startup", "Refer teams via host incubator", "Incubation manager", "Ongoing"),
 ("Dubai Chambers (Dubai Chamber of Digital Economy / Dubai International Chamber)", "F", "Expand North Star – Dubai showcase accessible to Indian startups", "Demo-ready startup", "Route Demo Day winners to Expand North Star", "International relations", "Annual (Oct)"),
 ("Y Combinator", "B, E", "Aspirational target for strongest teams", "Product + progress + team", "Prepare 1–2 applications/year from Programme C", "Programme director", "Year 2+"),
]
dump("analysis", {"_note": "Phase 2 & 5 analysis. Findings cite sources; implications/rankings are RECOMMENDATIONS.",
                  "yc": YCD, "similar": SIMILAR, "top": TOP})

# ------------------------------------------------------------------ Phase 5 formats
FORMATS = [
 ("Joint certificate programmes", "Co-designed certificate (e.g., AI venture building) with a partner university", "MBZUAI IEC, IIMA Dubai, Babson Academy", "High", "12–18 months"),
 ("International guest lectures", "Live/recorded sessions by partner faculty or founders", "MBZUAI, DIFC, startAD, in5", "Low", "1–2 months"),
 ("Faculty exchange", "Short visits or co-teaching; faculty development symposia", "Babson Academy (Price-Babson SEE), AUS, IIMA Dubai", "Medium", "6–12 months"),
 ("Student startup exchange", "Teams spend 1–4 weeks with a partner incubator", "BITS Pilani Dubai, Sheraa, Imperial Global Challenge Lab", "Medium", "6–12 months"),
 ("International startup immersion", "One-week Dubai/Abu Dhabi visit to hubs, investors and corporates", "in5, Dtec, Hub71, DFF Area 2071, IIMA Dubai", "Medium", "4–6 months"),
 ("Joint hackathons", "Online/onsite hackathons with partner students", "BITS Pilani Dubai, IIT Delhi–Abu Dhabi, Dtec/RIT", "Low", "2–3 months"),
 ("Cross-border startup competitions", "Joint India–UAE student competition", "IIT Delhi–Abu Dhabi AIC, Dubai Chambers, DFF", "Medium", "6–9 months"),
 ("Joint incubation programmes", "Shared incubation/soft-landing for alumni startups", "in5, Dtec SANDBOX, IIT Delhi–Abu Dhabi AIC", "High", "12+ months"),
 ("International mentoring", "Partner mentors join SKIPS mentor boards online", "MBZUAI IEC, startAD, Hub71 community", "Low", "1–3 months"),
 ("Research collaboration", "Joint research on entrepreneurship, family business, AI adoption", "AUS (family business), Khalifa University, SSES", "Medium", "12 months"),
 ("Joint venture-building programmes", "Co-run venture studio track", "IIMA Ventures / IIMA Dubai, Imperial Enterprise Lab", "High", "18+ months"),
 ("International demo days", "SKIPS teams pitch at international events", "Expand North Star (Dubai Chambers), MBZUAI Build It Demo Day", "Low–Medium", "3–6 months"),
]
dump("partner_formats", {"_note": "Phase 5 – RECOMMENDATION.", "formats": FORMATS})
print(f"weeks {len(weeks)} | sessions {len(sessions)} | ventures {len(VENT)} | yc {len(YCD)} | top {len(TOP)} | formats {len(FORMATS)}")
