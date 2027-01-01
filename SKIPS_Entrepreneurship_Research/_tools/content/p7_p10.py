"""Phases 7-10: incubation model, financial model inputs, student journey/outcomes, roadmap, risks, proposal text.
Everything here is RECOMMENDATION or ASSUMPTION (clearly labelled); facts are referenced to record IDs already in _data.
Run: python _tools/content/p7_p10.py -> _data/plan.json"""
import json, pathlib
ROOT = pathlib.Path(__file__).resolve().parents[2]
D = lambda n: json.loads((ROOT / "_data" / f"{n}.json").read_text(encoding="utf-8"))
inst, prg, ptn, eco = (D(n)["records"] for n in ("institutions", "programmes", "partners", "ecosystem"))
cur, ven, an = D("curriculum"), D("ventures"), D("analysis")
L = 100_000  # one lakh

# ------------------------------------------------------------------ Phase 7 incubation ecosystem
STAGES = [
 ("0 · Awareness & E-Cell", "All SKIPS students", "Year-round", "E-Cell events, ideathons, founder talks, internal Smart India Hackathon round, Hult Prize campus round",
  "Open to all", "Participation", "E-Cell faculty advisor + student committee", "Smart India Hackathon (PRG-044); Hult Prize"),
 ("1 · Pre-incubation (Venture Studio)", "Teams from Programmes A/B/C or open call", "6 months", "Desk space, weekly mentor clinics, ₹25,000–50,000 micro-grant from SKIPS, no-code/cloud credits, SSIP 2.0 PoC application support",
  "Validated problem + ≥20 interviews + committed team of 2–5", "No equity; milestone-based micro-grants", "Venture Studio Manager", "SSIP 2.0 (PRG-041); Microsoft for Startups; AWS Activate"),
 ("2 · Incubation", "Teams with working MVP and first users", "12–18 months", "Dedicated seats, legal/CA/IP clinics, investor connects, grant applications (SISFS, NIDHI-PRAYAS, TIDE 2.0), industry pilots",
  "MVP + customer evidence + registered entity (or plan to register)", "Optional 1–2% equity or service fee only once SKIPS funds >₹5 lakh (recommended; board decision)", "Incubation Manager", "SISFS via approved incubator (PRG-030); NIDHI (PRG-032); TIDE 2.0 (PRG-043); GUSEC; i-Hub"),
 ("3 · Acceleration & referral", "Ventures with revenue/traction", "3–6 months", "Accelerator application support, Demo Day, investor introductions, UAE market-entry (Expand North Star)",
  "Revenue or signed pilots; investor-readiness score ≥70%", "None (referral model)", "School Director + EIR", "CIIE.CO/IIMA Ventures; GVFL; TiE Ahmedabad Angels; Dubai Chambers (PTN)"),
 ("4 · Alumni founder network", "Graduated founders", "Ongoing", "Office hours, alumni Demo Day, mentoring of new cohorts, recruitment of SKIPS interns",
  "Any SKIPS founder", "Voluntary give-back", "Alumni relations", "Headstart/eChai communities"),
]
GOVERNANCE = [
 ("Governing Board (School Advisory Board)", "VC/Provost (chair), School Director, 2 industry founders, 1 investor, 1 incubation expert (e.g., from EDII/GUSEC), 1 student founder", "Quarterly", "Strategy, budget approval, equity & IP policy, annual review"),
 ("Investment & Grants Committee", "School Director, finance officer, 2 external investors/mentors", "Monthly / per call", "Micro-grant decisions, SSIP/SISFS recommendation, conflict-of-interest declarations"),
 ("Selection Committee", "Venture Studio Manager, 2 faculty (business + technology), 2 external mentors", "Each intake", "Pre-incubation and incubation selection using published rubric"),
 ("Academic Committee", "Programme faculty leads for A/B/C, Dean Academics nominee", "Each term", "Curriculum quality, credits, assessment moderation"),
 ("Ethics & IP Committee", "Legal advisor, IP expert, faculty member", "As needed", "IP ownership disputes, ethics review (health/data ventures), policy compliance"),
 ("Student E-Cell", "Elected student office-bearers + faculty advisor", "Monthly", "Events, community, awareness pipeline"),
]
POLICIES = [
 ("IP ownership", "Students own IP they create in courses and extracurricular work. IP created with significant university resources or funded research: shared per written agreement (recommended default 'student-owned with licence-back to SKIPS for teaching'). Benchmarked on student-friendly policies referenced in Phase 1 (e.g., Waterloo 'creator-owned').", "Recommendation"),
 ("Equity", "No equity for pre-incubation. Incubation: equity only where SKIPS invests cash (recommended 1–2% cap), otherwise service fee. GUSEC's zero-cost model shows equity-free incubation is viable locally.", "Recommendation"),
 ("Academic flexibility", "Venture work counts for credits in Programme C; a semester/year 'startup break' with re-entry for founders; attendance flexibility for incubated founders (as allowed under Gujarat SSIP guidance).", "Recommendation"),
 ("Conflict of interest", "Mentors and investors declare interests; no mentor may invest in a team they assess during the same cohort without disclosure to the committee.", "Recommendation"),
 ("Data & ethics", "Ventures handling health or personal data follow India's DPDP Act basics and an ethics checklist before pilots.", "Recommendation"),
]
TEAM_ROLES = [
 ("School Director (Entrepreneurship)", 1, "Model A: 0.5 FTE existing faculty; B/C: full-time", "Founder/academic with venture experience; leads partnerships and governance"),
 ("Programme faculty (business)", "1–3", "Per model", "MBA/PGDM faculty trained via Price-Babson SEE (PTN) or EDII faculty development"),
 ("Programme faculty (technology)", "1–2", "B/C", "B.Tech faculty for AI/no-code and MVP build labs"),
 ("Venture Studio / Incubation Manager", 1, "B/C", "Runs pre-incubation & incubation operations, grant applications"),
 ("Entrepreneur-in-Residence (EIR)", "1–2", "C", "Experienced founders, part-time; NIDHI-EIR style stipends where eligible"),
 ("Programme coordinator / admin", "1–2", "All", "Scheduling, LMS, events, compliance"),
 ("External mentor pool", "15–40", "All", "Founders, investors, CA/legal/IP experts from TiE Ahmedabad, GCCI, alumni; paid honorarium or pro bono"),
]
INFRA = [
 ("Venture Studio (pre-incubation)", "Model B", "~3,000 sq ft: 40 open seats, 2 meeting rooms, pitch corner", "Reuse existing campus space; fit-out cost in workbook 10 Model B"),
 ("Incubation centre", "Model C", "~10,000 sq ft: 100 seats, 6 cabins, event hall", "Benchmark: PDEU IIC 20,000 sq ft (ECO record)"),
 ("Maker / prototyping lab", "Model C", "3D printers, electronics bench, IoT kits", "Or access iCreate iLab / IIT Gandhinagar IIEC under MoU (lower cost)"),
 ("Digital stack", "All", "LMS, Airtable/Notion workspace, startup credits, video studio corner", "Microsoft for Startups, AWS Activate (PRG records)"),
 ("Demo Day venue", "All", "Auditorium with streaming", "Existing auditorium"),
]
INC_KPI = [("Pre-incubated teams per year", 10, 25, 40), ("Ventures incubated (cumulative)", 0, 8, 20), ("SSIP PoC grants won", 3, 8, 15),
           ("External grants/funding raised (₹ lakh, cumulative)", 5, 40, 120), ("Registered companies (cumulative)", 2, 8, 18),
           ("Mentor hours delivered", 200, 600, 1200), ("Ventures with revenue", 2, 6, 12)]

# ------------------------------------------------------------------ Phase 8 financial model inputs (ASSUMPTIONS)
ASSUME = [  # label, A, B, C, unit, basis
 ("Students enrolled – Year 1", 40, 120, 250, "students", "Assumption: A = one pilot cohort; B = Programmes A+B; C = A+B+C + open incubation"),
 ("Annual enrolment growth", 0.25, 0.25, 0.20, "%", "Assumption"),
 ("Fee per student (blended)", 15000, 40000, 60000, "INR", "Assumption – SKIPS fee policy not public; set by SKIPS"),
 ("Faculty FTE", 1, 3, 6, "FTE", "Assumption (see Team Roles)"),
 ("Avg faculty cost", 1800000, 1800000, 2000000, "INR/yr", "Assumption – replace with SKIPS HR actuals"),
 ("Mentor hours per team", 10, 20, 30, "hours", "Assumption"),
 ("Mentor rate", 2000, 2500, 3000, "INR/hour", "Assumption – honorarium"),
 ("Teams per cohort – Year 1", 10, 30, 60, "teams", "≈ students ÷ 4"),
 ("Annual salary increment", 0.06, 0.06, 0.06, "%", "Assumption"),
]
# fixed lines (₹ lakh) Y1,Y2,Y3 ; driver lines are formulas in build (Faculty cost, External mentor cost, Student programme fees)
FIXED = {
 "A": {"Guest speaker cost": (1.5, 1.8, 2), "Infrastructure": (3, 1, 1), "Software and technology": (1, 1.2, 1.5), "Events and competitions": (2, 2.5, 3),
       "Startup grants": (0, 0, 0), "International collaboration": (0, 1, 2), "Marketing and outreach": (1, 1, 1.5), "Administrative expenses": (3, 3.3, 3.6),
       "Executive education": (0, 2, 4), "Sponsored programmes": (0, 0, 2), "Corporate innovation workshops": (0, 1, 2), "Government grants": (0, 0, 0),
       "Industry partnerships": (1, 2, 3), "Alumni contributions": (0, 0, 0), "Sponsored startup challenges": (1, 2, 3)},
 "B": {"Guest speaker cost": (4, 5, 6), "Infrastructure": (25, 8, 8), "Software and technology": (4, 5, 6), "Events and competitions": (8, 10, 12),
       "Startup grants": (10, 15, 20), "International collaboration": (5, 10, 15), "Marketing and outreach": (5, 6, 7), "Administrative expenses": (12, 13, 14),
       "Executive education": (5, 10, 15), "Sponsored programmes": (5, 8, 12), "Corporate innovation workshops": (4, 8, 12), "Government grants": (0, 10, 20),
       "Industry partnerships": (5, 8, 12), "Alumni contributions": (0, 1, 2), "Sponsored startup challenges": (3, 5, 8)},
 "C": {"Guest speaker cost": (8, 10, 12), "Infrastructure": (150, 30, 30), "Software and technology": (10, 12, 15), "Events and competitions": (20, 25, 30),
       "Startup grants": (40, 60, 80), "International collaboration": (20, 30, 40), "Marketing and outreach": (12, 14, 16), "Administrative expenses": (40, 45, 50),
       "Executive education": (20, 35, 50), "Sponsored programmes": (15, 25, 35), "Corporate innovation workshops": (10, 20, 30), "Government grants": (0, 50, 100),
       "Industry partnerships": (15, 25, 35), "Alumni contributions": (0, 3, 6), "Sponsored startup challenges": (8, 12, 16)},
}
NOTES = {"Startup grants": "SKIPS micro-grants; teams also apply to SSIP/SISFS (external money not shown as SKIPS revenue)",
         "Government grants": "Only if SKIPS wins institutional support (e.g., TBI/AIC/nodal status) – uncertain; set 0 for conservative case",
         "Infrastructure": "Y1 includes fit-out; later years maintenance",
         "Student programme fees": "Formula: students × growth × fee (Assumptions)", "Faculty cost": "Formula: FTE × cost × increment",
         "External mentor cost": "Formula: teams × growth × hours × rate", "International collaboration": "Immersion subsidy, partner visits, Babson SEE fees"}
ESSENTIAL = {"Faculty cost", "External mentor cost", "Infrastructure", "Software and technology", "Administrative expenses", "Events and competitions", "Student programme fees"}

def model_numbers(k):
    i = "ABC".index(k); a = {x[0]: x[1 + i] for x in ASSUME}
    out = {}
    for y in range(3):
        g = (1 + a["Annual enrolment growth"]) ** y
        drv = {"Faculty cost": a["Faculty FTE"] * a["Avg faculty cost"] * (1 + a["Annual salary increment"]) ** y,
               "External mentor cost": a["Teams per cohort – Year 1"] * g * a["Mentor hours per team"] * a["Mentor rate"],
               "Student programme fees": a["Students enrolled – Year 1"] * g * a["Fee per student (blended)"]}
        cost = drv["Faculty cost"] + drv["External mentor cost"] + sum(v[y] * L for n, v in FIXED[k].items() if n in COSTS)
        rev = drv["Student programme fees"] + sum(v[y] * L for n, v in FIXED[k].items() if n not in COSTS)
        out[y + 1] = (round(cost), round(rev), round(rev - cost))
    return out
COSTS = {"Guest speaker cost", "Infrastructure", "Software and technology", "Events and competitions", "Startup grants",
         "International collaboration", "Marketing and outreach", "Administrative expenses"}
PROJ = {k: model_numbers(k) for k in "ABC"}
FIN_KPI = [("Students enrolled", "40 / 120 / 250", "Per Assumptions × growth", "Enrolment records"),
           ("Cost per student (₹)", "Model output", "Falls with scale", "Total cost ÷ students"),
           ("Revenue diversification (non-fee share)", "≥20% (B), ≥35% (C) by Y3", "", "Finance ledger"),
           ("External funding attracted by ventures (₹ lakh)", "5 / 40 / 120 cumulative", "", "Grant/investment letters"),
           ("Sponsor/partner organisations", "3 / 8 / 15", "", "Signed agreements"),
           ("Programme completion rate", "≥85%", "", "LMS"), ("Student satisfaction (NPS)", "≥40", "", "End-of-course survey")]

# ------------------------------------------------------------------ Phase 9 student journey & outcomes
JOURNEY = [
 ("Discover", "Year 1 / first term", "Orientation talk, E-Cell events, ideathon, YC Startup School self-study", "Curiosity; problem awareness", "E-Cell participation ≥30% of first-years"),
 ("Learn", "Programme A (12 weeks)", "Opportunity discovery, interviews, business model, no-code prototype", "Validated idea + prototype", "≥60% teams reach ≥20 interviews"),
 ("Build", "Programme B (24 weeks)", "MVP, pilots, sales, finance, legal, pitch", "MVP + first customer/pilot", "≥40% teams with paying customer or paid pilot"),
 ("Launch", "Programme C / pre-incubation", "Venture Studio, SSIP PoC grant, registration", "Registered venture or funded PoC", "≥30% of C teams register; ≥3 SSIP grants/yr"),
 ("Grow", "Incubation (12–18 months)", "Grants, investors, accelerator applications, UAE immersion", "Revenue, funding, hires", "≥5 ventures raise external funding by Y3"),
 ("Give back", "Alumni", "Mentoring, Demo Day judging, hiring SKIPS interns", "Founder network", "≥50% alumni founders mentor annually"),
]
PATHWAYS = [("Founder", "Starts/continues venture via incubation", "Programmes B/C + incubation"),
            ("Startup employee / early hire", "Joins startups (incl. SKIPS ventures, Hub71 startups via internships)", "Programme A/B + internship pool"),
            ("Intrapreneur / corporate innovation", "Leads innovation inside firms", "Programme A/B + corporate challenge projects"),
            ("Family-business transformation", "Applies venture tools to family firms (strong in Gujarat)", "Programme B + family-business track"),
            ("Social entrepreneur", "Impact ventures, NGO partnerships", "Programme B/C + Hult Prize"),
            ("Higher study / research", "MSc/PhD in innovation, AI (e.g., MBZUAI)", "Programme C + research projects")]
OUTCOME_KPI = [("Students completing an entrepreneurship programme", 40, 150, 300, "Enrolment/completion"),
               ("Customer interviews conducted (total)", 800, 3000, 6000, "Evidence logs"),
               ("MVPs built", 10, 35, 70, "Demo records"),
               ("Ventures with paying customers", 2, 10, 25, "Sales evidence"),
               ("Registered startups (cumulative)", 2, 8, 18, "MCA/DPIIT certificates"),
               ("DPIIT-recognised startups (cumulative)", 1, 5, 12, "Certificates"),
               ("SSIP/SISFS/NIDHI grants won", 3, 10, 20, "Award letters"),
               ("Accelerator/incubator admissions (external)", 0, 3, 8, "Offer letters"),
               ("Students in international immersion", 0, 20, 40, "Travel records"),
               ("Graduates employed in startups or innovation roles", 5, 20, 45, "Placement data"),
               ("Women-led teams (% of teams)", "30%", "35%", "40%", "Team records")]

# ------------------------------------------------------------------ Phase 10 roadmap detail, calendar, risks
OWN = {"First 30 days": ("School Director (designate)", "2027-02-01", "2027-03-02"), "Days 31–60": ("School Director + Academic Committee", "2027-03-03", "2027-04-01"),
       "Days 61–90": ("Programme faculty + E-Cell", "2027-04-02", "2027-05-01"), "Months 4–6": ("Venture Studio Manager", "2027-05-02", "2027-07-31"),
       "Months 7–12": ("School Director + Governing Board", "2027-08-01", "2028-01-31")}
ROAD_DETAIL = {
 "Complete initial benchmarking": ("—", "Phase 1–6 research (done)"), "Identify academic programme structure": ("Benchmarking", "Approved A/B/C structure"),
 "Identify faculty and external experts": ("Programme structure", "Faculty & mentor roster"), "Shortlist startup partners": ("Benchmarking", "Partner shortlist (workbook 03)"),
 "Develop initial curriculum": ("Programme structure", "Curricula 05–07 adapted and approved"), "Finalise course design": ("Curriculum", "Academic council approval"),
 "Develop session plans": ("Course design", "Session plans (workbook 08) localised"), "Approach incubators and accelerators": ("Partner shortlist", "Letters of intent with i-Hub / iCreate / GUSEC"),
 "Identify international collaboration opportunities": ("Partner shortlist", "First approaches: Dubai Chambers, IIMA Dubai, BITS Dubai"),
 "Develop student selection process": ("Course design", "Application form + rubric"), "Launch pilot cohort": ("Selection", "Pilot cohort of 40 (Programme A)"),
 "Conduct entrepreneurship orientation": ("Pilot launch", "Orientation week"), "Begin problem discovery": ("Orientation", "Team evidence logs"),
 "Establish student E-Cell": ("—", "E-Cell constitution"), "Start mentor engagement": ("Mentor roster", "Mentor clinic schedule"),
 "Run MVP development": ("Problem discovery", "Prototypes"), "Conduct customer validation": ("MVP", "Validation scorecards"),
 "Organise startup challenge": ("E-Cell", "Internal challenge / SIH round"), "Start pre-incubation": ("Governance", "Venture Studio open; SSIP registration"),
 "Conduct first demo day": ("Pilot completion", "Demo Day with external jury"), "Expand the programme": ("Pilot evaluation", "Programme B cohort"),
 "Establish institutional partnerships": ("LOIs", "2–3 signed MoUs"), "Submit eligible startup accelerator applications": ("Demo Day", "Applications to NSRCEL/SkyDeck/YC etc."),
 "Build an annual entrepreneurship calendar": ("—", "Published calendar"), "Evaluate the first cohort": ("Demo Day", "Evaluation report vs KPIs")}
CALENDAR = [("Jul", "Programme B/C cohort starts; orientation", "—", "Confirm UAE immersion dates", "Cohort launch"),
            ("Aug", "Problem discovery; interviews", "Smart India Hackathon internal round (SIH cycle Aug–Dec)", "—", "Teams formed"),
            ("Sep", "Market & business model", "GCCI / iCreate events", "Guest lectures (MBZUAI/DIFC online)", "Validation gate"),
            ("Oct", "MVP build", "Expand North Star, Dubai (Oct)", "Best teams to Dubai", "International showcase"),
            ("Nov", "Pilots & sales", "Hult Prize campus round (typical window – check)", "—", "First customers"),
            ("Dec", "Finance & legal", "SIH Grand Finale (Dec)", "—", "Term review"),
            ("Jan", "Trimester 2 starts", "National Startup Day (16 Jan)", "Price-Babson SEE (Jan) faculty training", "Showcase"),
            ("Feb", "Growth & GTM", "TiE / GVFL investor sessions", "—", "Pre-incubation intake"),
            ("Mar", "Funding & pitch", "SSIP grant submissions", "—", "Pitch v2"),
            ("Apr", "Demo Day rehearsal", "SKIPS Demo Day", "Partner jury", "Demo Day"),
            ("May", "Programme A summer cohort", "—", "Price-Babson SEE (May)", "Cohort evaluation"),
            ("Jun", "Incubation reviews", "—", "Plan next-year partnerships", "Annual report")]
RISKS = [("Low student enrolment", "Medium", "High", "Start as credit-bearing elective in existing MBA/PGDM/B.Tech; scholarships; showcase early wins", "School Director"),
         ("Faculty capability gap", "High", "High", "Price-Babson SEE / EDII training; co-teaching with EIRs and practitioners", "Dean Academics"),
         ("Mentor availability and quality", "Medium", "Medium", "Pool from TiE, GCCI, alumni; honorarium; mentor rating in workbook 09", "Venture Studio Manager"),
         ("Students prioritise placements over ventures", "High", "Medium", "Startup-break policy; count venture work for credits; founder-career pathways", "Academic Committee"),
         ("Funding/budget shortfall", "Medium", "High", "Start with Model A; grow to B only after KPIs; diversify revenue (exec ed, sponsors)", "Governing Board"),
         ("Government grant uncertainty", "Medium", "Medium", "Model grants at 0 in conservative case; apply for nodal/TBI status early", "Director"),
         ("International partnerships slow or stall", "High", "Low", "Begin with low-cost formats (guest lectures, Expand North Star); no dependence in Year 1", "International Relations"),
         ("IP / equity disputes", "Low", "High", "Publish IP & equity policy before first cohort; founder agreements (U15)", "Ethics & IP Committee"),
         ("Outdated programme information", "High", "Medium", "Re-verify fees/deadlines each cohort; tracker statuses; annual research refresh", "Programme coordinator"),
         ("Low-quality ventures / 'idea without evidence'", "Medium", "Medium", "Evidence-based gates (20 / 40 / 100 interviews), validation scorecards", "Selection Committee"),
         ("Over-reliance on one champion", "Medium", "High", "Governing board, documented processes, deputy roles", "Provost"),
         ("Regulatory issues in health/finance ventures", "Low", "High", "Ethics checklist; non-diagnostic / no-lending scope for student pilots; expert review", "Ethics & IP Committee")]

# ------------------------------------------------------------------ Proposal text
def cnt(rs, **kv): return sum(all(r.get(k) == v for k, v in kv.items()) for r in rs)
top_ptn = sorted([p for p in ptn if all(isinstance(p.get(k), int) for k in ("relevance", "accessibility", "cost", "credibility", "benefit"))],
                 key=lambda p: -(p["relevance"] * .3 + p["accessibility"] * .2 + p["cost"] * .15 + p["credibility"] * .15 + p["benefit"] * .2))
fmt = lambda v: f"₹{v / L:,.1f} lakh"
P = {}
P["Executive summary"] = [
 "SKIPS University can establish a School of Entrepreneurship & Venture Creation that turns classroom learning into real ventures, using one common curriculum spine shared by MBA, PGDM, B.Tech and other students working in interdisciplinary teams.",
 f"The recommendation rests on research recorded in this project: {len(inst)} institutions benchmarked across six regions, {len(prg)} startup programmes, {len(ptn)} international partner candidates ({cnt(ptn, country='UAE')} in the UAE) and {len(eco)} India/Gujarat ecosystem entries, each with a source URL and evidence level.",
 "Three programme formats are proposed – A: 12-week Entrepreneurship Foundation; B: 24-week Startup & Venture Building; C: 3-trimester Venture Creation – connected to a Venture Studio (pre-incubation) and, at scale, a full incubation centre.",
 f"Start with Model A (pilot) in 2027: Year-1 cost ≈ {fmt(PROJ['A'][1][0])} against revenue ≈ {fmt(PROJ['A'][1][1])} under stated assumptions; move to Model B only when pilot KPIs are met.",
 "Priority actions in the first 90 days: register SKIPS under Gujarat SSIP 2.0, appoint a School Director, approve Programme A, sign letters of intent with Ahmedabad incubators (i-Hub, iCreate, GUSEC) and open first conversations with Dubai Chambers, IIMA Dubai and BITS Pilani Dubai.",
 "Evidence note: facts cite sources; curriculum, scores, budgets and targets are recommendations or assumptions and are labelled as such. No partnership with any organisation is claimed."]
P["Vision and mission"] = ["Vision (recommended): To be Gujarat's leading university school where every student can learn to build a venture, and the best student ventures reach national and international markets.",
 "Mission: (1) teach evidence-based entrepreneurship to every discipline; (2) give student teams real customers, mentors and funding routes; (3) connect Ahmedabad's ecosystem with global hubs, especially the UAE; (4) measure outcomes transparently."]
P["Why entrepreneurship education matters"] = [
 "Leading universities embed entrepreneurship across disciplines rather than only in business schools – e.g., Stanford, MIT, Babson, Aalto and the Stockholm School of Entrepreneurship (a joint school of six Stockholm universities) (workbook 01 / 03 records).",
 "In India, national schemes (Startup India recognition, SISFS, NIDHI, TIDE 2.0) and Gujarat's SSIP 2.0 and startup policy create unusually accessible funding routes for student ventures (workbook 02/04).",
 "For SKIPS students, entrepreneurship skills also improve employability, intrapreneurship and family-business transformation – important in Gujarat's enterprise economy (interpretation)."]
P["Global academic benchmarking findings"] = [
 f"{len(inst)} institutions were benchmarked (USA {cnt(inst, region='USA')}, Europe {cnt(inst, region='Europe')}, India {cnt(inst, region='India')}, Middle East {cnt(inst, region='Middle East')}, Asia {cnt(inst, region='Asia')}, Australia/Canada/Other {cnt(inst, region='Australia/Canada/Other')}). Most records are 'Partially verified' from official pages; full syllabi were rarely public.",
 "Common patterns (interpretation): experiential, team-based courses; customer-discovery methods (Lean LaunchPad / I-Corps 100-interview standard); venture-creation programmes that award credit for building a company (e.g., Chalmers, Waterloo Enterprise Co-op); university incubators linked to courses (Berkeley SkyDeck, MIT delta v).",
 "Outdated or closed programmes were flagged (e.g., Oxford Foundry/Elevate, Aalto Ventures Program; Peking University sources 2012–17)."]
P["Indian academic benchmarking findings"] = [
 f"{cnt(inst, region='India')} Indian institutions were benchmarked, including IIM Ahmedabad (CIIE/IIMA Ventures), IIT Bombay (SINE, Desai Sethi School), IIT Madras, ISB, EDII, GTU, PDEU, Ahmedabad University and NPTEL's 12-week MOOC format.",
 "Ahmedabad already has strong institutional incubators (IIMA Ventures, AU VentureStudio, GUSEC, CrAdLE, PDEU IIC) – SKIPS should position as a feeder and partner, not a competitor, in its first years (recommendation)."]
P["Global startup programme findings"] = [
 f"{len(prg)} programmes were catalogued with application requirements, eligibility and how SKIPS students participate (classification A–F).",
 "Y Combinator's standard deal is US$500k ($125k for 7% + $375k uncapped MFN SAFE); it selects primarily on team and progress; Startup School is free and includes co-founder matching (workbook 02 'YC Deep Dive').",
 "Top opportunities for SKIPS are accessible, low-cost routes: SSIP 2.0, i-Hub, iCreate, CIIE.CO, cloud credits, YC Startup School, Smart India Hackathon, Hult Prize, NSRCEL, SISFS, NIDHI-PRAYAS, TIDE 2.0 and Expand North Star (workbook 02 'Top Opportunities')."]
P["Recommended academic structure"] = [
 "One common foundation, three formats, four role pathways: every team includes strategy (MBA), operations/marketing/finance (PGDM), build (B.Tech) and domain roles (other disciplines).",
 "Each week has two 120-minute sessions (concept studio + build workshop) and 6–11 hours of independent venture work. Credits assume 30 notional hours per credit – to be confirmed by SKIPS's academic council.",
 "Assessment is evidence-based: 10 components with weights summing to 100 per programme, 30 rubric criteria, peer/mentor moderation and an external Demo Day jury (workbook 09)."]
for k, t in (("A", "Three-month curriculum"), ("B", "Six-month curriculum"), ("C", "Three-trimester curriculum")):
    ov = {o[0]: o[1] for o in cur["overview"][k]}
    wk = [w for w in cur["weeks"] if w["prog"] == k]
    P[t] = [f"{ov['Programme name']}: {ov['Duration']}. Objective – {ov['Objective']}.",
            f"Weekly sequence: " + "; ".join(f"{w['week']} {w['title']}" for w in wk) + ".",
            f"Capstone: {ov['Capstone']}. Exit: {ov['Exit outcome']}. Full detail: workbook 0{'567'['ABC'.index(k)]} and 08."]
P["Interdisciplinary learning model"] = ["Twelve illustrative venture models show how disciplines combine: " + "; ".join(f"{m['model']} ({m['disciplines']})" for m in ven["models"]) + ".",
 "Teams are formed through an 8-step mechanism: skills inventory, problem marketplace, balanced matching (≥3 disciplines, ≥1 builder), team charter, role cards, fortnightly health checks, a re-formation window after the validation gate, and founder agreements before incubation."]
P["International collaboration strategy"] = [f"{len(ptn)} candidates were scored on relevance, accessibility, cost, credibility and student benefit. Top five: " + "; ".join(p["organisation"] for p in top_ptn[:5]) + ".",
 "Sequence (recommendation): Year 1 – guest lectures, Expand North Star showcase, faculty training at Babson; Year 2 – Dubai immersion week (in5, Dtec, IIMA Dubai, BITS Dubai), joint hackathon; Year 3 – joint certificate or venture-building programme and soft-landing for alumni startups.",
 "Gaps: no public partnership contacts were found; some UAE academic-partnership evidence dates from 2021–22; no Indian-university MoU was found for MBZUAI or NUS. No partnership exists or is claimed."]
P["Gujarat startup ecosystem integration"] = [f"{len(eco)} ecosystem entries map schemes, incubators, investors and communities with whether students can use them independently.",
 "Key actions: (1) register SKIPS under SSIP 2.0 so teams can access ₹2.5 lakh PoC grants; (2) route validated teams to i-Hub, iCreate, GUSEC, GTU Ventures or PDEU IIC; (3) invite CIIE.CO/IIMA Ventures, GVFL and TiE Ahmedabad Angels to Demo Day; (4) use GCCI ASPIRE and NASSCOM CoE Gandhinagar for industry problems and pilots; (5) aim for Gujarat startup-scheme nodal status in Year 2–3.",
 "Caution: Gujarat sustenance-allowance figures conflict across sources and the 2026 industrial-policy changes need confirmation on the official portal."]
P["Incubation centre model"] = ["Five stages: " + "; ".join(f"{s[0]} – {s[3]}" for s in STAGES) + ".",
 "Governance: " + "; ".join(f"{g[0]} ({g[2]})" for g in GOVERNANCE) + ".",
 "Policies: " + " ".join(f"{p[0]}: {p[1]}" for p in POLICIES)]
P["Faculty and mentor requirements"] = ["; ".join(f"{r[0]} – {r[1]} ({r[2]}): {r[3]}" for r in TEAM_ROLES) + "."]
P["Infrastructure"] = ["; ".join(f"{i[0]} [{i[1]}]: {i[2]}. {i[3]}" for i in INFRA) + "."]
P["Financial feasibility"] = [f"Model {k}: " + "; ".join(f"Y{y} cost {fmt(v[0])}, revenue {fmt(v[1])}, surplus {fmt(v[2])}" for y, v in PROJ[k].items()) + "." for k in "ABC"] + \
 ["All figures are assumptions (fees, salaries, space) that SKIPS finance must replace with actuals; the workbook recalculates automatically. Government grants are uncertain and can be set to zero for a conservative case."]
P["Implementation roadmap"] = ["; ".join(f"{w}: " + ", ".join(a for ww, a in [] ) for w in []) or "12-month plan in workbook 11: First 30 days (approvals, faculty, partners), Days 31–60 (course design, session plans, incubator LOIs), Days 61–90 (pilot cohort, E-Cell, mentors), Months 4–6 (MVPs, validation, challenge, pre-incubation, first Demo Day), Months 7–12 (expansion, partnerships, accelerator applications, calendar, evaluation)."]
P["Student outcome framework"] = ["Journey: " + " → ".join(f"{j[0]} ({j[1]})" for j in JOURNEY) + ".",
 "Career pathways: " + "; ".join(p[0] for p in PATHWAYS) + ".",
 "Outcome KPIs (Y1/Y2/Y3 targets, recommendation): " + "; ".join(f"{k[0]} {k[1]}/{k[2]}/{k[3]}" for k in OUTCOME_KPI) + "."]
P["Risks and mitigation"] = ["; ".join(f"{r[0]} (likelihood {r[1]}, impact {r[2]}): {r[3]}" for r in RISKS) + "."]
P["Final recommendations"] = ["1. Approve Programme A as a credit-bearing pilot (40 students) for 2027 and appoint a School Director.",
 "2. Register SKIPS under SSIP 2.0 and publish a student-friendly IP & equity policy before the first cohort.",
 "3. Sign letters of intent with two Ahmedabad incubators (i-Hub, iCreate or GUSEC) as the incubation route while SKIPS builds its Venture Studio.",
 "4. Train 2–3 faculty (Price-Babson SEE or EDII) and build a 20-person mentor pool through TiE Ahmedabad, GCCI and alumni.",
 "5. Start low-cost UAE engagement (Dubai Chambers/Expand North Star, IIMA Dubai, BITS Pilani Dubai); defer costly formats until Year 2.",
 "6. Move to Model B (Venture Studio + Programme B) only when Year-1 KPIs are met; review Model C in Year 3.",
 "7. Re-verify all programme facts (fees, deadlines, policies) before each cohort; keep the research tracker live."]
P["Complete references and source directory"] = ["All sources are listed with URL, access date and use in 14_Complete_Research_Sources_and_References.xlsx; record IDs in workbooks 01–04 link facts to sources."]

json.dump({"_note": "Phases 7–10 – RECOMMENDATION / ASSUMPTION. Generated by _tools/content/p7_p10.py.",
           "stages": STAGES, "governance": GOVERNANCE, "policies": POLICIES, "team_roles": TEAM_ROLES, "infra": INFRA, "inc_kpi": INC_KPI,
           "assume": ASSUME, "fixed": FIXED, "notes": NOTES, "essential": sorted(ESSENTIAL), "proj": PROJ, "fin_kpi": FIN_KPI,
           "journey": JOURNEY, "pathways": PATHWAYS, "outcome_kpi": OUTCOME_KPI,
           "road_owner": OWN, "road_detail": ROAD_DETAIL, "calendar": CALENDAR, "risks": RISKS, "proposal": P},
          open(ROOT / "_data" / "plan.json", "w", encoding="utf-8"), indent=1, ensure_ascii=False)
for k in "ABC": print(k, {y: tuple(round(x / L, 1) for x in v) for y, v in PROJ[k].items()})
