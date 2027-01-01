"""Build every SKIPS research deliverable from _data/*.json.

Usage:  python -I _tools/build.py   (run from SKIPS_Entrepreneurship_Research/)

The JSON files in _data/ are the single source of truth. Workbooks, the
proposal skeleton and the dashboard are regenerated from them, so research is
added to JSON and this script is re-run. Do not hand-edit generated files
unless you also copy the change back into _data/.
"""
import json
import sys
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule, DataBarRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "_data"
TODAY = date.today().isoformat()

NAVY = "1F2A44"
HEAD_FILL = PatternFill("solid", fgColor=NAVY)
HEAD_FONT = Font(bold=True, color="FFFFFF", name="Calibri", size=10)
BODY_FONT = Font(name="Calibri", size=10)
LINK_FONT = Font(name="Calibri", size=10, color="1F5FBF", underline="single")
THIN = Side(style="thin", color="D0D4DC")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
WRAP = Alignment(wrap_text=True, vertical="top")

STATUS = ["Queued", "In progress", "Partially verified", "Verified", "Unavailable", "Outdated / inactive", "Excluded (duplicate)"]
EVIDENCE = ["Verified fact", "Reasonable interpretation", "Recommendation", "Unavailable publicly"]
REGIONS = ["USA", "Europe", "India", "Middle East", "Asia", "Australia/Canada/Other"]
YESNO = ["Yes", "No", "Partial", "Unknown"]
PROG_TYPES = ["Undergraduate course", "Postgraduate course", "MBA elective", "Minor / specialisation", "Certificate",
              "Diploma", "Executive education", "Startup incubator", "Venture creation programme", "Degree programme", "MOOC"]
PRG_CATS = ["Accelerator", "Incubator", "Founder fellowship", "University programme", "Venture builder", "Grant",
            "Competition", "Innovation challenge", "Founder community", "Government programme",
            "Deep-tech commercialisation", "Immersion / exchange", "Perks / credits programme"]
FILL_ROWS = 150  # rows pre-formatted with formulas and dropdowns


def load(name):
    return json.loads((DATA / f"{name}.json").read_text(encoding="utf-8"))


def opt(name, default=None):
    f = DATA / f"{name}.json"
    return json.loads(f.read_text(encoding="utf-8")) if f.exists() else (default if default is not None else {})


def ptn_score(r):
    v = [r.get(k) for k in ("relevance", "accessibility", "cost", "credibility", "benefit")]
    return round((v[0] * .3 + v[1] * .2 + v[2] * .15 + v[3] * .15 + v[4] * .2) * 20) if all(isinstance(x, (int, float)) for x in v) else ""


# --------------------------------------------------------------------------- helpers
def about_sheet(wb, title, purpose, extra=()):
    ws = wb.active
    ws.title = "About"
    rows = [
        (title, ""),
        ("Project", "Establishing the SKIPS School of Entrepreneurship & Venture Creation"),
        ("Purpose", purpose),
        ("Research reference date", "January 2027"),
        ("Generated", TODAY),
        ("Source of truth", "_data/*.json, rebuilt by _tools/build.py"),
        ("", ""),
        ("Evidence levels", ""),
        ("Verified fact", "Taken directly from an official source whose URL is recorded in the row."),
        ("Reasonable interpretation", "Inferred from official material; the reasoning is stated in notes."),
        ("Recommendation", "Our proposal for SKIPS, not a claim about any institution."),
        ("Unavailable publicly", "Searched for and not found; left blank rather than invented."),
        ("", ""),
        ("Record status", ""),
        ("Verified", "Key facts and the full syllabus or session plan were read on an official page or document."),
        ("Partially verified", "Key facts were confirmed from official pages through search. The full syllabus or session plan was not obtained."),
        ("Outdated / inactive", "The programme was closed or replaced, or the newest official source is several years old."),
        ("Located via search", "Status in sources.json for a URL found through web search whose page has not yet been opened and archived."),
        *extra,
    ]
    for r in rows:
        ws.append(list(r))
    ws["A1"].font = Font(bold=True, size=14, color=NAVY)
    for c in ("A2", "A3", "A4", "A5", "A6", "A8"):
        ws[c].font = Font(bold=True)
    ws.column_dimensions["A"].width = 28
    ws.column_dimensions["B"].width = 100
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = WRAP
    return ws


def table(wb, name, headers, rows=(), widths=None, validations=None, link_cols=(), pct_col=None,
          pct_formula=None, status_col=None, fill_rows=FILL_ROWS, note=None):
    """Write a formatted, filterable table. validations: {header: [options]}"""
    ws = wb.create_sheet(name[:31])
    start = 1
    if note:
        ws.cell(row=1, column=1, value=note).font = Font(italic=True, color="5A6275", size=9)
        start = 2
    for i, h in enumerate(headers, 1):
        c = ws.cell(row=start, column=i, value=h)
        c.fill, c.font, c.alignment, c.border = HEAD_FILL, HEAD_FONT, Alignment(wrap_text=True, vertical="center"), BORDER
        ws.column_dimensions[get_column_letter(i)].width = (widths or {}).get(h, max(12, min(40, len(h) + 4)))
    ws.row_dimensions[start].height = 32
    rows = list(rows)
    last = start + max(len(rows), fill_rows)
    for r_i, row in enumerate(rows, start + 1):
        for c_i, val in enumerate(row, 1):
            c = ws.cell(row=r_i, column=c_i, value=val)
            c.font, c.alignment, c.border = BODY_FONT, WRAP, BORDER
            if headers[c_i - 1] in link_cols and isinstance(val, str) and val.startswith("http"):
                c.hyperlink, c.font = val, LINK_FONT
    for r in range(start + 1, last + 1):
        for c_i in range(1, len(headers) + 1):
            ws.cell(row=r, column=c_i).border = BORDER
        if pct_col and pct_formula:
            col = headers.index(pct_col) + 1
            c = ws.cell(row=r, column=col, value=pct_formula.format(r=r))
            c.number_format = "0%"
    ws.freeze_panes = ws.cell(row=start + 1, column=3 if len(headers) > 3 else 1)
    ws.auto_filter.ref = f"A{start}:{get_column_letter(len(headers))}{last}"
    for h, opts in (validations or {}).items():
        col = get_column_letter(headers.index(h) + 1)
        dv = DataValidation(type="list", formula1='"' + ",".join(opts) + '"', allow_blank=True)
        dv.add(f"{col}{start + 1}:{col}{last}")
        ws.add_data_validation(dv)
    if pct_col:
        col = get_column_letter(headers.index(pct_col) + 1)
        rng = f"{col}{start + 1}:{col}{last}"
        ws.conditional_formatting.add(rng, DataBarRule(start_type="num", start_value=0, end_type="num", end_value=1, color="4F7DC9"))
    if status_col:
        col = get_column_letter(headers.index(status_col) + 1)
        rng = f"{col}{start + 1}:{col}{last}"
        for val, color in (("Verified", "D7F0DD"), ("Partially verified", "FFF1C9"), ("In progress", "E3ECFA"),
                           ("Unavailable", "F6D6D6"), ("Outdated / inactive", "E6E6E6")):
            ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=[f'"{val}"'],
                                                          fill=PatternFill("solid", fgColor=color)))
    return ws


def pick(records, cols_map, headers):
    """Map JSON records to header order. cols_map: header -> json key."""
    return [[rec.get(cols_map.get(h, ""), "") if cols_map.get(h) else "" for h in headers] for rec in records]


def save(wb, fname):
    path = ROOT / fname
    wb.save(path)
    return path


# --------------------------------------------------------------------------- 01 institutions
INST_H = ["ID", "Institution", "Country", "City", "Region", "Official Website", "Entrepreneurship Centre / School",
          "Programme / Course Name", "Programme Type", "Target Students", "Eligibility", "Duration", "Credits",
          "Curriculum (public)", "Module Breakdown", "Session Plan Available", "Practical Assignments / Projects",
          "Venture-Building Requirement", "Internship / Incubation", "Faculty & Mentor Involvement",
          "Assessment Method", "Final Deliverables", "Funding / Investor Access", "Fees", "Programme Outcomes",
          "International Partnerships", "Syllabus / Handbook URL", "Official Source URL", "Research Date",
          "Lessons for SKIPS", "Evidence Level", "Status", "Completeness"]
INST_MAP = {h: k for h, k in zip(INST_H, ["id", "name", "country", "city", "region", "website", "centre", "programme",
            "programme_type", "target", "eligibility", "duration", "credits", "curriculum", "modules", "session_plan",
            "assignments", "venture_req", "incubation", "mentors", "assessment", "deliverables", "funding", "fees",
            "outcomes", "intl_partners", "syllabus_url", "source_url", "research_date", "lessons", "evidence", "status"])}
# completeness = filled cells between Official Website (F) and Official Source URL (AB): 23 fields
INST_PCT = '=IF(B{r}="","",COUNTA(F{r}:AB{r})/23)'
INST_VAL = {"Region": REGIONS, "Programme Type": PROG_TYPES, "Session Plan Available": YESNO, "Evidence Level": EVIDENCE, "Status": STATUS}
INST_W = {"Institution": 34, "Programme / Course Name": 30, "Curriculum (public)": 40, "Module Breakdown": 40, "Lessons for SKIPS": 40}
INST_LINKS = ("Official Website", "Syllabus / Handbook URL", "Official Source URL")


def build_01(inst):
    wb = Workbook()
    about_sheet(wb, "01 · Global University Entrepreneurship Benchmark",
                "Benchmark 100+ institutions teaching entrepreneurship, innovation and venture creation. "
                "Completeness = share of the 23 research fields (Official Website … Official Source URL) that are filled.")
    recs = inst["records"]
    kw = dict(widths=INST_W, validations=INST_VAL, link_cols=INST_LINKS, pct_col="Completeness", pct_formula=INST_PCT, status_col="Status")
    table(wb, "Master Institution Database", INST_H, pick(recs, INST_MAP, INST_H), **kw)
    for sheet, regs in (("India Benchmark", ["India"]), ("USA Benchmark", ["USA"]), ("Europe Benchmark", ["Europe"]),
                        ("Middle East Benchmark", ["Middle East"]), ("Asia-Pacific Benchmark", ["Asia"]),
                        ("Australia-Canada-Other", ["Australia/Canada/Other"])):
        sub = [r for r in recs if r.get("region") in regs]
        table(wb, sheet, INST_H, pick(sub, INST_MAP, INST_H), fill_rows=max(40, len(sub)),
              note="View generated from Master Institution Database by build.py – edit _data/institutions.json, not this sheet.", **kw)
    R = lambda r: r.get("research_date", TODAY)
    src = lambda r: r.get("syllabus_url") or r.get("source_url") or r.get("website", "")
    yn = lambda v: "" if not v else ("No" if str(v).strip().lower().startswith("no") else "Yes")
    cur_rows = [[r["name"], r.get("programme", ""), r.get("programme_type", ""), r.get("credits", ""), r.get("duration", ""),
                 r.get("curriculum") or r.get("modules", ""), r.get("assignments", ""), yn(r.get("venture_req")),
                 r.get("outcomes", ""), src(r), r.get("evidence", "")] for r in recs if r.get("programme")]
    table(wb, "Course Curriculum Comparison",
          ["Institution", "Course", "Level", "Credits", "Duration", "Core Topics", "Teaching Method",
           "Venture Build Required", "Learning Outcomes", "Source URL", "Evidence Level"], cur_rows,
          widths={"Institution": 30, "Course": 40, "Core Topics": 45, "Learning Outcomes": 45}, link_cols=("Source URL",),
          validations={"Venture Build Required": YESNO, "Evidence Level": EVIDENCE}, fill_rows=max(FILL_ROWS, len(cur_rows)),
          note="One row per benchmarked programme. Blank = not found in official sources (never estimated).")
    ses_rows = []
    for r in recs:
        for s_ in r.get("sessions", []):
            ses_rows.append([r["name"], r.get("programme", ""), s_.get("week", ""), s_.get("title", ""), s_.get("topics", ""),
                             s_.get("activity", ""), s_.get("reading", ""), src(r), "Verified fact"])
    for r in recs:
        if r.get("sessions"):
            continue
        for res in r.get("resources", []):
            if res.get("type") in ("Syllabus", "Session plan", "Curriculum PDF", "Handbook"):
                ses_rows.append([r["name"], res.get("title", ""), "Full plan in source document", "", "", "", "",
                                 res.get("url", ""), "Verified fact"])
    table(wb, "Session Plan Repository",
          ["Institution", "Course", "Week / Session", "Session Title", "Topics", "Activity / Exercise",
           "Reading / Case", "Source URL", "Evidence Level"], ses_rows,
          widths={"Institution": 30, "Course": 45, "Topics": 45, "Activity / Exercise": 35}, link_cols=("Source URL",),
          validations={"Evidence Level": EVIDENCE}, fill_rows=max(300, len(ses_rows)),
          note="Week-by-week rows are transcribed only where the plan was read in full. Other rows point to the official "
               "syllabus document still to be transcribed in Phase 3.")
    ass_rows = []
    for r in recs:
        comps = r.get("assessment_components", [])
        for c_ in comps:
            ass_rows.append([r["name"], r.get("programme", ""), c_.get("component", ""), c_.get("weight", ""), "",
                             "", src(r), r.get("evidence", "")])
        if not comps and (r.get("assessment") or r.get("deliverables")):
            ass_rows.append([r["name"], r.get("programme", ""), "Overall (as published)", "",
                             "; ".join(x for x in (r.get("assessment", ""), r.get("deliverables", "")) if x), "", src(r), r.get("evidence", "")])
    table(wb, "Assessment & Evaluation",
          ["Institution", "Course", "Component", "Weight %", "Description", "Rubric Public", "Source URL", "Evidence Level"], ass_rows,
          widths={"Institution": 30, "Course": 35, "Description": 60}, link_cols=("Source URL",),
          validations={"Rubric Public": YESNO, "Evidence Level": EVIDENCE}, fill_rows=max(FILL_ROWS, len(ass_rows)))
    inc_rows = [[r["name"], r.get("centre", ""), r.get("incubation", ""), r.get("funding", ""), "", r.get("target", ""), "",
                 r.get("source_url") or r.get("website", ""), r.get("evidence", "")]
                for r in recs if r.get("incubation") or r.get("funding")]
    table(wb, "Startup Incubation Models",
          ["Institution", "Incubator / Centre", "Stages Supported", "Funding Offered", "Equity Policy",
           "Student Access", "IP Policy", "Source URL", "Evidence Level"], inc_rows,
          widths={"Institution": 30, "Incubator / Centre": 40, "Stages Supported": 45, "Funding Offered": 40, "Student Access": 30},
          link_cols=("Source URL",), validations={"Evidence Level": EVIDENCE}, fill_rows=max(FILL_ROWS, len(inc_rows)),
          note="Equity and IP policies were not captured in Phase 1 searches. They are left blank for Phase 7 rather than assumed.")
    res_rows, n = [], 0
    for r in recs:
        for res in r.get("resources", []) + ([{"title": "Syllabus / course page", "url": r["syllabus_url"], "type": "Syllabus"}]
                                             if r.get("syllabus_url") and r["syllabus_url"] not in [x.get("url") for x in r.get("resources", [])] else []):
            n += 1
            res_rows.append([f"RES-{n:03d}", r["name"], res.get("title", ""), res.get("type", "Other"), res.get("url", ""), "", R(r)])
    table(wb, "Downloadable Resources & Links",
          ["Resource ID", "Institution", "Resource Title", "Type", "URL", "Local Copy (Source_Documents/)", "Accessed"], res_rows,
          widths={"Institution": 30, "Resource Title": 50, "URL": 50}, link_cols=("URL",), fill_rows=max(FILL_ROWS, len(res_rows)),
          validations={"Type": ["Syllabus", "Handbook", "Curriculum PDF", "Brochure", "Session plan", "Reading list", "Case list", "Other"]},
          note="Links were located through search. 'Local Copy' stays blank until a file is downloaded into Source_Documents/ and checked.")
    gap_rows = [[r["name"], r.get("gaps", ""), "Official website + web search (Phase 1)", r.get("lessons", ""), R(r)]
                for r in recs if r.get("gaps") or r.get("status") == "Outdated / inactive"]
    table(wb, "Research Gaps & Observations",
          ["Institution", "Missing Information", "Sources Tried", "Observation", "Date"], gap_rows,
          widths={"Institution": 30, "Missing Information": 55, "Observation": 60}, fill_rows=max(FILL_ROWS, len(gap_rows)))
    return save(wb, "01_Global_University_Entrepreneurship_Benchmark.xlsx")


# --------------------------------------------------------------------------- 02 programmes
PRG_H = ["ID", "Programme", "Organisation", "Country", "City", "Region", "Official Website", "Category",
         "What They Give", "Invests In (Sectors / Startup Types)", "Portfolio / Track Record", "Target Audience", "Student Eligibility", "Founder Eligibility", "Stage Accepted", "Duration",
         "Application Process", "Application Requirements", "Deadline / Status", "Selection Process",
         "Curriculum & Activities", "Mentorship Model", "Funding / Investment", "Equity Terms", "Grants",
         "Fees", "Format", "International Applicants", "Indian Students Eligible", "University Partnership Possible",
         "Alumni / Success Stories", "Application URL", "Official Sources", "How SKIPS Students Participate",
         "Classification (A–F)", "Research Date", "Evidence Level", "Status", "Completeness"]
PRG_MAP = {h: k for h, k in zip(PRG_H, ["id", "name", "organisation", "country", "city", "region", "website", "category",
           "gives", "invests_in", "portfolio", "audience", "student_elig", "founder_elig", "stage", "duration", "app_process", "app_reqs", "deadline",
           "selection", "curriculum", "mentorship", "funding", "equity", "grants", "fees", "format", "intl", "indian",
           "uni_partner", "alumni", "app_url", "sources", "skips_path", "classification", "research_date", "evidence", "status"])}
PRG_PCT = '=IF(B{r}="","",COUNTA(G{r}:AH{r})/28)'
PRG_VAL = {"Region": ["Global"] + REGIONS, "Category": PRG_CATS, "Format": ["Online", "In-person", "Hybrid", "Unknown"],
           "International Applicants": YESNO, "Indian Students Eligible": YESNO, "University Partnership Possible": YESNO,
           "Evidence Level": EVIDENCE, "Status": STATUS}
PRG_LINKS = ("Official Website", "Application URL", "Official Sources")
CLASS_NOTE = ("Classification codes: A = students apply directly · B = needs existing startup/team · C = faculty/university "
              "institutional collaboration · D = university ecosystem partner · E = funding/investment · F = international immersion")


def build_02(prg):
    wb = Workbook()
    about_sheet(wb, "02 · Global Accelerators, Incubators & Startup Programmes",
                "Directory of 50+ programmes SKIPS students, faculty and founders can access. Completeness = share of 28 research fields filled.",
                extra=[("", ""), ("Classification", CLASS_NOTE)])
    recs = prg["records"]
    kw = dict(widths={"Programme": 30, "Curriculum & Activities": 40, "How SKIPS Students Participate": 40},
              validations=PRG_VAL, link_cols=PRG_LINKS, pct_col="Completeness", pct_formula=PRG_PCT, status_col="Status")
    table(wb, "Master Programme Directory", PRG_H, pick(recs, PRG_MAP, PRG_H), note=CLASS_NOTE, **kw)
    views = (("Global Accelerators", lambda r: r.get("category") == "Accelerator" and r.get("region") != "India"),
             ("University Startup Programmes", lambda r: r.get("category") == "University programme"),
             ("India Startup Ecosystem", lambda r: r.get("region") == "India"),
             ("Middle East Startup Ecosystem", lambda r: r.get("region") == "Middle East"),
             ("Founder Fellowships", lambda r: r.get("category") == "Founder fellowship"),
             ("Grants & Funding", lambda r: r.get("category") in ("Grant", "Government programme") or "E" in r.get("classification", "")))
    for sheet, f in views:
        sub = [r for r in recs if f(r)]
        table(wb, sheet, PRG_H, pick(sub, PRG_MAP, PRG_H), fill_rows=max(30, len(sub)),
              note="View generated from Master Programme Directory by build.py.", **kw)
    table(wb, "What They Give & Invest In",
          ["ID", "Programme", "Official Website", "Region", "What They Give", "Equity Terms", "Invests In (Sectors / Startup Types)",
           "Stage Accepted", "Who Can Apply (Founder Eligibility)", "Portfolio / Track Record", "Application URL", "Research Date"],
          [[r.get("id", ""), r.get("name", ""), r.get("website", ""), r.get("region", ""), r.get("gives", ""), r.get("equity", ""),
            r.get("invests_in", ""), r.get("stage", ""), r.get("founder_elig", ""), r.get("portfolio", "") or "Not published",
            r.get("app_url", "") or r.get("website", ""), r.get("research_date", "")] for r in recs],
          link_cols=("Official Website", "Application URL"),
          widths={"Programme": 28, "What They Give": 45, "Invests In (Sectors / Startup Types)": 40, "Who Can Apply (Founder Eligibility)": 40, "Portfolio / Track Record": 40},
          note="Figures marked (reported) come from secondary sources; 'sources differ' marks conflicts. Confirm on the official website before acting.")
    table(wb, "Application Requirements",
          ["Programme", "Application Requirements", "Deadline / Status", "Selection Process", "Application URL", "Research Date"],
          [[r.get("name", ""), r.get("app_reqs", ""), r.get("deadline", ""), r.get("selection", ""), r.get("app_url", ""), r.get("research_date", "")] for r in recs],
          link_cols=("Application URL",), widths={"Application Requirements": 50})
    table(wb, "Student Eligibility",
          ["Programme", "Student Eligibility", "Founder Eligibility", "Stage Accepted", "International Applicants", "Indian Students Eligible", "Classification (A–F)"],
          [[r.get("name", ""), r.get("student_elig", ""), r.get("founder_elig", ""), r.get("stage", ""), r.get("intl", ""), r.get("indian", ""), r.get("classification", "")] for r in recs],
          validations={"International Applicants": YESNO, "Indian Students Eligible": YESNO})
    table(wb, "Institutional Partnerships",
          ["Programme", "Organisation", "University Partnership Possible", "Partnership Route", "Contact Department", "Source URL"],
          [[r.get("name", ""), r.get("organisation", ""), r.get("uni_partner", ""),
            ("Institutional relationship (MoU / ecosystem partner / host campus round)" if any(c in r.get("classification", "") for c in "CD")
             else "No institutional agreement needed – students/teams apply directly"),
            "Programme office via official website", (r.get("sources") or r.get("website", "")).split(" | ")[0]] for r in recs],
          link_cols=("Source URL",), validations={"University Partnership Possible": YESNO})
    an = opt("analysis", {"yc": [], "similar": [], "top": []})
    yc_topics = ["How YC works", "Startup selection criteria", "Application process", "Interview process",
                 "Founder expectations", "Programme structure", "Mentorship", "Funding and equity model", "Demo Day",
                 "Alumni network", "Startup success stories", "What students should achieve before applying",
                 "How SKIPS can prepare students for YC applications"]
    table(wb, "YC Deep Dive", ["#", "Topic", "Findings", "Implication for SKIPS", "Source URL", "Source Date", "Evidence Level"],
          [[i, t, *( (y[1], y[2], y[3], "Accessed Jan 2027", y[4]) if (y := next((y for y in an["yc"] if y[0] == t), None)) else ("", "", "", "", ""))]
           for i, t in enumerate(yc_topics, 1)], fill_rows=len(yc_topics),
          widths={"Findings": 60, "Implication for SKIPS": 45}, link_cols=("Source URL",), validations={"Evidence Level": EVIDENCE})
    table(wb, "YC-Similar Programmes", ["#", "Programme", "Similarity to YC", "Key Difference", "Fit for SKIPS Students", "Source URL"],
          [[i, *row] for i, row in enumerate(an["similar"], 1)] or [[i, "", "", "", "", ""] for i in range(1, 11)],
          fill_rows=10, link_cols=("Source URL",), widths={"Key Difference": 45, "Programme": 28})
    table(wb, "Top Opportunities for SKIPS",
          ["Rank", "Programme", "Classification (A–F)", "Why It Fits SKIPS", "Readiness Required", "Next Action", "Owner", "Target Date"],
          [[i, *row] for i, row in enumerate(an["top"], 1)], note="Ranking and actions are RECOMMENDATIONS (research team, Jan 2027); programme facts are in the Master Programme Directory.",
          widths={"Why It Fits SKIPS": 45, "Next Action": 35, "Programme": 30}, fill_rows=25)
    return save(wb, "02_Global_Accelerators_Incubators_and_Startup_Programs.xlsx")


# --------------------------------------------------------------------------- 03 partners
PTN_H = ["ID", "Organisation", "Country", "City", "Type", "Relevant Department", "Official Website",
         "Existing Collaboration Model", "Partnership Opportunities", "Collaboration Formats (#)", "Contact Department",
         "Public Partnership Contact", "Eligibility", "Benefits to SKIPS", "Complexity", "Suggested First Approach",
         "Relevance (1-5)", "Accessibility (1-5)", "Cost (1-5, 5=low)", "Credibility (1-5)", "Student Benefit (1-5)",
         "Priority Score", "Source URL", "Research Date", "Evidence Level", "Status"]
PTN_MAP = {"ID": "id", "Organisation": "organisation", "Country": "country", "City": "city", "Type": "type", "Status": "status",
           "Relevant Department": "dept", "Official Website": "website", "Existing Collaboration Model": "model",
           "Partnership Opportunities": "opportunities", "Collaboration Formats (#)": "formats", "Contact Department": "contact",
           "Public Partnership Contact": "existing", "Eligibility": "eligibility", "Benefits to SKIPS": "benefits", "Complexity": "complexity",
           "Suggested First Approach": "approach", "Relevance (1-5)": "relevance", "Accessibility (1-5)": "accessibility",
           "Cost (1-5, 5=low)": "cost", "Credibility (1-5)": "credibility", "Student Benefit (1-5)": "benefit",
           "Source URL": "source_url", "Research Date": "research_date", "Evidence Level": "evidence"}
# weights: relevance 30, accessibility 20, cost 15, credibility 15, student benefit 20 -> 0-100
PTN_SCORE = '=IF(COUNT(Q{r}:U{r})<5,"",ROUND((Q{r}*0.3+R{r}*0.2+S{r}*0.15+T{r}*0.15+U{r}*0.2)*20,0))'
FORMATS = ["Joint certificate programmes", "International guest lectures", "Faculty exchange", "Student startup exchange",
           "International startup immersion", "Joint hackathons", "Cross-border startup competitions",
           "Joint incubation programmes", "International mentoring", "Research collaboration",
           "Joint venture-building programmes", "International demo days"]


def build_03(ptn):
    wb = Workbook()
    about_sheet(wb, "03 · International University & Ecosystem Partnerships",
                "Candidate partners for SKIPS. No partnership is claimed unless officially verified. "
                "Priority Score (0–100) = 20 × (0.30·Relevance + 0.20·Accessibility + 0.15·Cost + 0.15·Credibility + 0.20·Student Benefit).")
    score = ["1", "2", "3", "4", "5"]
    recs = ptn["records"]
    kw = dict(widths={"Organisation": 34, "Partnership Opportunities": 40, "Benefits to SKIPS": 40},
              validations={"Complexity": ["Low", "Medium", "High"], "Relevance (1-5)": score, "Accessibility (1-5)": score,
                           "Cost (1-5, 5=low)": score, "Credibility (1-5)": score, "Student Benefit (1-5)": score,
                           "Evidence Level": EVIDENCE, "Status": STATUS},
              link_cols=("Official Website", "Source URL"), pct_col=None, status_col="Status")
    for sheet, sub in (("Partner Database", recs), ("UAE Focus", [r for r in recs if r.get("country") == "UAE"])):
        ws = table(wb, sheet, PTN_H, pick(sub, PTN_MAP, PTN_H), fill_rows=max(80, len(sub)) if sheet == "Partner Database" else 40, **kw)
        col = PTN_H.index("Priority Score") + 1
        for r in range(2, ws.max_row + 1):
            ws.cell(row=r, column=col, value=PTN_SCORE.format(r=r))
        L = get_column_letter(col)
        ws.conditional_formatting.add(f"{L}2:{L}{ws.max_row}", DataBarRule(start_type="num", start_value=0, end_type="num", end_value=100, color="2E8B57"))
    fm = {f[0]: f for f in opt("partner_formats", {"formats": []})["formats"]}
    table(wb, "Collaboration Formats", ["#", "Format", "Description", "Typical Partners", "Cost Band", "Time to Launch"],
          [[i, f, *(fm[f][1:] if f in fm else ("", "", "", ""))] for i, f in enumerate(FORMATS, 1)], fill_rows=len(FORMATS),
          note="Descriptions, partner fits, cost bands and timelines are RECOMMENDATIONS.", widths={"Description": 45, "Typical Partners": 45})
    ranked = sorted([r for r in recs if ptn_score(r) != ""], key=lambda r: -ptn_score(r))
    fmt_name = lambda codes: "; ".join(FORMATS[int(c) - 1] for c in str(codes).replace(" ", "").split(",") if c.isdigit())
    table(wb, "Shortlist", ["Rank", "Organisation", "Priority Score", "Recommended Format", "First Approach", "Owner", "Target Date", "Status"],
          [[i, r["organisation"], ptn_score(r), fmt_name(r.get("formats", "")), r.get("approach", ""), "SKIPS International Relations / School Director",
            "", "Not contacted"] for i, r in enumerate(ranked, 1)], fill_rows=20,
          note="Ranked by Priority Score. Scores are research-team judgements (Recommendation). No partnership exists or is claimed.",
          widths={"Organisation": 40, "Recommended Format": 45, "First Approach": 50})
    return save(wb, "03_International_University_and_Ecosystem_Partnerships.xlsx")


# --------------------------------------------------------------------------- 04 ecosystem
ECO_H = ["ID", "Name", "Category", "Organisation", "City", "State", "Official Website", "Description", "Eligibility",
         "Funding / Support Limit", "Application Requirements", "Application Link", "Access for SKIPS Students",
         "Relevance to SKIPS", "Contact Department", "Source URL", "Source Date", "Research Date", "Evidence Level", "Status"]
ECO_MAP = {"ID": "id", "Name": "name", "Category": "category", "State": "state", "Access for SKIPS Students": "access", "Status": "status",
           "Organisation": "organisation", "City": "city", "Official Website": "website", "Description": "description", "Eligibility": "eligibility",
           "Funding / Support Limit": "funding", "Application Requirements": "app_reqs", "Application Link": "app_link",
           "Relevance to SKIPS": "relevance", "Contact Department": "contact", "Source URL": "source_url", "Source Date": "source_date",
           "Research Date": "research_date", "Evidence Level": "evidence"}
ECO_CATS = ["Government scheme", "State policy", "Incubator", "University incubator", "Angel network", "Venture capital",
            "Startup community", "Industry association", "Corporate innovation", "Competition", "Grant"]


def build_04(eco):
    wb = Workbook()
    about_sheet(wb, "04 · India & Gujarat Startup Ecosystem",
                "Practical support available to SKIPS students, with focus on Ahmedabad, Gandhinagar and Gujarat. "
                "Access column says whether students can use it on their own or SKIPS needs a formal relationship.")
    recs = eco["records"]
    kw = dict(widths={"Name": 32, "Description": 40, "Eligibility": 35},
              validations={"Category": ECO_CATS, "Access for SKIPS Students": ["Independent", "Institutional relationship needed", "Unknown"],
                           "Evidence Level": EVIDENCE, "Status": STATUS},
              link_cols=("Official Website", "Application Link", "Source URL"), status_col="Status")
    table(wb, "Ecosystem Directory", ECO_H, pick(recs, ECO_MAP, ECO_H), **kw)
    for sheet, cats in (("Government Schemes & Policy", ("Government scheme", "State policy", "Grant")),
                        ("Gujarat Incubators", ("Incubator", "University incubator")),
                        ("Investors (Angel & VC)", ("Angel network", "Venture capital")),
                        ("Communities & Associations", ("Startup community", "Industry association", "Corporate innovation")),
                        ("Competitions", ("Competition",))):
        sub = [r for r in recs if r.get("category") in cats and (sheet != "Gujarat Incubators" or r.get("state") == "Gujarat")]
        table(wb, sheet, ECO_H, pick(sub, ECO_MAP, ECO_H), fill_rows=max(30, len(sub)), note="View generated by build.py.", **kw)
    table(wb, "Potential Mentors",
          ["Name", "Role", "Organisation", "Expertise", "Public Professional Profile", "Connection Route", "Approach Status"],
          link_cols=("Public Professional Profile",), note="Public professional information only. No personal contact details.",
          validations={"Approach Status": ["Not contacted", "Contacted", "Agreed", "Declined"]})
    return save(wb, "04_India_Gujarat_Startup_Ecosystem.xlsx")


# --------------------------------------------------------------------------- 05-07 curriculum
CUR_H = ["Course Code (proposed)", "Course Title", "Module", "Week / Session", "Learning Objectives", "Detailed Topics",
         "Teaching Methodology", "Practical Activity", "Case Study", "Software / Tools", "Assignment",
         "Expected Student Output", "Assessment Criteria", "Contact Hours", "Independent Learning Hours", "Benchmark Source"]
PATH_H = ["Module", "Common Foundation (all students)", "MBA Role", "PGDM Role", "B.Tech Role", "Other Disciplines Role", "Team Deliverable"]


def curriculum_wb(fname, title, purpose, weeks_sheets, key=None, extra=None):
    cur = opt("curriculum", {"overview": {}, "weeks": [], "pathways": [], "assessment": {}})
    wb = Workbook()
    about_sheet(wb, title, purpose, extra=[("", ""), ("Evidence level", "All curriculum content is a RECOMMENDATION designed for SKIPS, "
                                            "benchmarked against Phase 1 institutions (Benchmark Source column: record ID – name – URL). "
                                            "It does not reproduce any institution's syllabus."),
                                           ("Session pattern", "Two 120-minute sessions per week (S1 concept studio, S2 build workshop); see workbook 08.")])
    ov = {o[0]: o for o in cur["overview"].get(key, [])}
    table(wb, "Programme Overview", ["Item", "Detail", "Evidence / Benchmark"],
          [[i, *(ov[i][1:] if i in ov else ("", ""))] for i in ("Programme name", "Duration", "Objective", "Eligibility", "Target cohort size",
                                 "Learning outcomes", "Credit structure", "Delivery mode", "Faculty & mentors",
                                 "Capstone", "Final presentation / Demo Day", "Exit outcome")],
          widths={"Detail": 70, "Evidence / Benchmark": 40}, fill_rows=12)
    wk = {w["week"]: w for w in cur["weeks"] if w["prog"] == key}
    WK = ["code", "title", "module", "week", "obj", "topics", "method", "activity", "case", "tools", "assignment", "output", "criteria", "contact", "self", "bench"]
    for sheet, labels in weeks_sheets:
        ws = table(wb, sheet, CUR_H, [[wk[lab][k] for k in WK] if lab in wk else ["", "", "", lab] + [""] * (len(CUR_H) - 4) for lab in labels],
                   widths={"Learning Objectives": 35, "Detailed Topics": 40, "Practical Activity": 30}, fill_rows=len(labels),
                   link_cols=("Benchmark Source",))
        n = len(labels) + 2
        ws.cell(row=n, column=13, value="Total hours").font = Font(bold=True)
        ws.cell(row=n, column=14, value=f"=SUM(N2:N{n-1})").font = Font(bold=True)
        ws.cell(row=n, column=15, value=f"=SUM(O2:O{n-1})").font = Font(bold=True)
    table(wb, "Learning Pathways", PATH_H, cur["pathways"], fill_rows=20,
          note="One common foundation; disciplines take role-based responsibilities inside interdisciplinary teams.",
          widths={h: 30 for h in PATH_H})
    asm = cur["assessment"].get(key, [])
    ws = table(wb, "Assessment Summary", ["Component", "Weight %", "When", "Evidence Required", "Assessed By"],
               [[a["component"], a["weight"], a["when"], a["evidence"], a["by"]] for a in asm], fill_rows=len(asm) + 1,
               widths={"Evidence Required": 50, "When": 28}, note="Rubrics for each component: workbook 09.")
    t = len(asm) + 3
    ws.cell(row=t, column=1, value="Total").font = Font(bold=True)
    ws.cell(row=t, column=2, value=f"=SUM(B3:B{t-1})").font = Font(bold=True)
    if extra:
        extra(wb)
    return save(wb, fname)


def build_curricula():
    out = [curriculum_wb("05_Three_Month_Entrepreneurship_Curriculum.xlsx", "05 · Programme A – Three-Month Entrepreneurship Foundation (12 weeks)",
                         "From problem identification to a validated business idea and initial prototype.",
                         [("Weekly Curriculum", [f"Week {i}" for i in range(1, 13)])], "A"),
           curriculum_wb("06_Six_Month_Startup_Venture_Building_Curriculum.xlsx", "06 · Programme B – Six-Month Startup & Venture Building (24 weeks)",
                         "From problem discovery to a tested MVP, initial customers and an investor-ready proposition.",
                         [("Weekly Curriculum", [f"Week {i}" for i in range(1, 25)])], "B"),
           curriculum_wb("07_Three_Trimester_Venture_Creation_Curriculum.xlsx", "07 · Programme C – Three-Trimester Venture Creation",
                         "T1 Discover & Validate · T2 Build & Launch · T3 Grow & Fundraise, ending in Demo Day.",
                         [("T1 Discover & Validate", [f"T1 Week {i}" for i in range(1, 13)]),
                          ("T2 Build & Launch", [f"T2 Week {i}" for i in range(1, 13)]),
                          ("T3 Grow & Fundraise", [f"T3 Week {i}" for i in range(1, 13)])], "C", venture_sheets)]
    return out


VEN_H = ["#", "Venture Model", "Disciplines", "Problem", "Target Customers", "Market Opportunity", "Team Roles",
         "MVP", "Revenue Model", "Validation Plan", "Suitable Programmes / Funding Route", "Expected Outcome", "Evidence Level"]


def venture_sheets(wb):
    v = opt("ventures", {"models": [], "team_formation": []})
    K = ["model", "disciplines", "problem", "customers", "opportunity", "roles", "mvp", "revenue", "validation", "programme", "outcome", "evidence"]
    table(wb, "Interdisciplinary Ventures", VEN_H, [[i, *[m[k] for k in K]] for i, m in enumerate(v["models"], 1)],
          fill_rows=len(v["models"]), widths={h: 32 for h in VEN_H[3:]},
          note="Phase 4 – illustrative venture models (RECOMMENDATION). Problems must be validated by student teams; programme names refer to workbook 02.")
    table(wb, "Team Formation", ["Step", "Mechanism", "When", "How it works"], [list(t) for t in v["team_formation"]],
          fill_rows=len(v["team_formation"]), widths={"Mechanism": 30, "How it works": 80},
          note="Phase 4 – team-formation mechanism (RECOMMENDATION). Peer ratings use workbook 09.")


# --------------------------------------------------------------------------- 08 session plans
SES_H = ["Programme", "Session #", "Session Title", "Duration", "Learning Outcome", "Pre-class Preparation",
         "Faculty Explanation", "Real-world Example", "Hands-on Exercise", "Group Activity", "Assignment",
         "Assessment", "Reading / Resource Links", "Benchmark Source"]


def build_08():
    wb = Workbook()
    about_sheet(wb, "08 · Detailed Session Plans", "Session-by-session teaching plans for all three programme formats.")
    ses = opt("curriculum", {"sessions": []})["sessions"]
    SK = ["n", "title", "duration", "outcome", "prep", "explain", "example", "exercise", "group", "assignment", "assessment", "reading", "bench"]
    for sheet, key, prog, n in (("12-Week Plan", "A", "A · 12-week", 24), ("24-Week Plan", "B", "B · 24-week", 48), ("3-Trimester Plan", "C", "C · 3-trimester", 72)):
        got = {s["n"]: s for s in ses if s["prog"] == key}
        table(wb, sheet, SES_H, [[prog, *[got[i][k] for k in SK]] if i in got else [prog, i] + [""] * (len(SES_H) - 2) for i in range(1, n + 1)], fill_rows=n,
              widths={h: 30 for h in SES_H[4:]}, link_cols=("Reading / Resource Links", "Benchmark Source"),
              note="RECOMMENDATION. Two 120-min sessions per week (S1 concept studio, S2 build workshop); adjust once SKIPS timetable is confirmed. Real-world examples are widely reported public cases at headline level.")
    return save(wb, "08_Detailed_Session_Plans.xlsx")


# --------------------------------------------------------------------------- 09 assessment
COMPONENTS = ["Problem discovery", "Customer interviews", "Market research", "Business model development", "MVP development",
              "Customer pilot validation", "Prototype demonstration", "Sales experiments", "Financial planning", "Final pitch"]


def build_09():
    wb = Workbook()
    about_sheet(wb, "09 · Assessment & Rubrics", "Practical, evidence-based assessment instead of examination-only grading.")
    cur = opt("curriculum", {"framework": [], "rubrics": [], "peer": [], "demo": []})
    fw = {f[0]: f for f in cur["framework"]}
    ws = table(wb, "Assessment Framework", ["Component", "Programme A Weight %", "Programme B Weight %", "Programme C Weight %",
                                            "Evidence Required", "Assessed By", "Timing"],
               [[c, *(fw[c][1:] if c in fw else ("", "", "", "", "", ""))] for c in COMPONENTS], fill_rows=len(COMPONENTS) + 2,
               widths={"Evidence Required": 45, "Timing": 30})
    t = len(COMPONENTS) + 2
    ws.cell(row=t, column=1, value="Total (must be 100)").font = Font(bold=True)
    for col in "BCD":
        ws[f"{col}{t}"] = f"=SUM({col}2:{col}{t-1})"
        ws.conditional_formatting.add(f"{col}{t}", FormulaRule(formula=[f"AND({col}{t}<>0,{col}{t}<>100)"], fill=PatternFill("solid", fgColor="F6D6D6")))
    table(wb, "Rubrics", ["Component", "Criterion", "Max Marks", "Excellent", "Good", "Satisfactory", "Needs Improvement"],
          [list(r) for r in cur["rubrics"]] or [[c, "", "", "", "", "", ""] for c in COMPONENTS for _ in range(3)],
          widths={h: 32 for h in ("Excellent", "Good", "Satisfactory", "Needs Improvement")},
          note="Bands: Excellent 90–100% of max · Good 70–89% · Satisfactory 50–69% · Needs Improvement <50%. Criterion marks show relative importance within a component; convert each component's total to its weight in the Assessment Framework.")
    table(wb, "Peer & Mentor Evaluation", ["Criterion", "Description", "Scale", "Weight %"], [list(p) for p in cur["peer"]], fill_rows=12,
          note="Peer/mentor score moderates individual grades within a team (±15% of team mark, recommended).")
    ws = table(wb, "Demo Day Scorecard", ["Criterion", "Description", "Max Marks", "Judge 1", "Judge 2", "Judge 3", "Average"],
               [[*d, "", "", "", ""] for d in cur["demo"]], fill_rows=10)
    for r in range(2, len(cur["demo"]) + 2):
        ws.cell(row=r, column=7, value=f'=IF(COUNT(D{r}:F{r})=0,"",ROUND(AVERAGE(D{r}:F{r}),1))')
    t = len(cur["demo"]) + 2
    ws.cell(row=t, column=2, value="Total").font = Font(bold=True)
    for col in "CG":
        ws[f"{col}{t}"] = f"=SUM({col}2:{col}{t-1})"
    return save(wb, "09_Assessment_and_Rubrics.xlsx")


# --------------------------------------------------------------------------- 10 financial
COST_LINES = ["Faculty cost", "External mentor cost", "Guest speaker cost", "Infrastructure", "Software and technology",
              "Events and competitions", "Startup grants", "International collaboration", "Marketing and outreach", "Administrative expenses"]
REV_LINES = ["Student programme fees", "Executive education", "Sponsored programmes", "Corporate innovation workshops",
             "Government grants", "Industry partnerships", "Alumni contributions", "Sponsored startup challenges"]


def build_10():
    wb = Workbook()
    about_sheet(wb, "10 · Three-Year Financial & Operational Model",
                "Three implementation models (A pilot, B medium, C advanced). All amounts in INR. Enter assumptions first; totals are formulas.",
                extra=[("", ""), ("Evidence level", "ASSUMPTIONS, not facts. SKIPS fees, salaries and space costs are not public; replace blue-sheet assumptions with SKIPS actuals and every total recalculates. Government grants are uncertain – set to 0 for a conservative case.")])
    pl = opt("plan", {"assume": [], "fixed": {}, "notes": {}, "essential": [], "fin_kpi": []})
    ws = table(wb, "Assumptions", ["Assumption", "Model A", "Model B", "Model C", "Unit", "Basis / Source"],
               [list(a) for a in pl["assume"]], fill_rows=20, widths={"Assumption": 32, "Basis / Source": 60},
               note=None)
    for r in range(2, len(pl["assume"]) + 2):
        for c in "BCD":
            ws[f"{c}{r}"].number_format = "0%" if ws[f"E{r}"].value == "%" else "#,##0"
    AR = {a[0]: i for i, a in enumerate(pl["assume"], 2)}
    def drv(line, mcol, y):
        g = f"(1+Assumptions!{mcol}{AR['Annual enrolment growth']})^{y}"
        if line == "Faculty cost":
            return f"=Assumptions!{mcol}{AR['Faculty FTE']}*Assumptions!{mcol}{AR['Avg faculty cost']}*(1+Assumptions!{mcol}{AR['Annual salary increment']})^{y}"
        if line == "External mentor cost":
            return f"=Assumptions!{mcol}{AR['Teams per cohort – Year 1']}*{g}*Assumptions!{mcol}{AR['Mentor hours per team']}*Assumptions!{mcol}{AR['Mentor rate']}"
        if line == "Student programme fees":
            return f"=Assumptions!{mcol}{AR['Students enrolled – Year 1']}*{g}*Assumptions!{mcol}{AR['Fee per student (blended)']}"
    for model in ("Model A - Pilot", "Model B - Medium", "Model C - Advanced"):
        k, mcol = model[6], "BCD"["ABC".index(model[6])]
        fx = pl["fixed"].get(k, {})
        def row(line, typ):
            vals = [drv(line, mcol, y) or (round(fx[line][y] * 100000) if line in fx else "") for y in range(3)] if pl["assume"] else ["", "", ""]
            return [line, typ, *vals, "Essential" if line in pl["essential"] else "Optional", pl["notes"].get(line, "Assumption (₹)")]
        ws = table(wb, model, ["Line", "Type", "Year 1", "Year 2", "Year 3", "Essential / Optional", "Notes"],
                   [row(c, "Cost") for c in COST_LINES] + [row(r, "Revenue") for r in REV_LINES],
                   fill_rows=len(COST_LINES) + len(REV_LINES), validations={"Essential / Optional": ["Essential", "Optional"]},
                   widths={"Line": 30, "Notes": 60, "Year 1": 14, "Year 2": 14, "Year 3": 14})
        for r in range(2, len(COST_LINES) + len(REV_LINES) + 2):
            for c in "CDE":
                ws[f"{c}{r}"].number_format = "#,##0"
        n = len(COST_LINES) + len(REV_LINES) + 1
        for i, (lab, f) in enumerate((("Total cost", 'SUMIF($B$2:$B${n},"Cost",{c}2:{c}{n})'),
                                      ("Total revenue", 'SUMIF($B$2:$B${n},"Revenue",{c}2:{c}{n})'),
                                      ("Surplus / (deficit)", "{c}{a}-{c}{b}")), start=n + 2):
            ws.cell(row=i, column=1, value=lab).font = Font(bold=True)
            for c in "CDE":
                ws[f"{c}{i}"] = "=" + f.format(c=c, n=n, a=n + 3, b=n + 2)
                ws[f"{c}{i}"].number_format = "#,##0;(#,##0)"
    ws = table(wb, "3-Year Projection", ["Model", "Metric", "Year 1", "Year 2", "Year 3"], fill_rows=9)
    r = 2
    for model in ("Model A - Pilot", "Model B - Medium", "Model C - Advanced"):
        n = len(COST_LINES) + len(REV_LINES) + 1
        for j, metric in enumerate(("Total cost", "Total revenue", "Surplus / (deficit)")):
            ws.cell(row=r, column=1, value=model)
            ws.cell(row=r, column=2, value=metric)
            for c in "CDE":
                ws[f"{c}{r}"] = f"='{model}'!{c}{n + 2 + j}"
                ws[f"{c}{r}"].number_format = "#,##0;(#,##0)"
            r += 1
    n = len(COST_LINES) + len(REV_LINES) + 1
    be = []
    for i, m in enumerate(("Model A - Pilot", "Model B - Medium", "Model C - Advanced"), 3):  # note row pushes data to row 3
        mc = "BCD"[i - 3]
        stud = f"Assumptions!{mc}{AR.get('Students enrolled – Year 1', 2)}" if AR else "1"
        be.append([m, f"='{m}'!C{n + 2}-'{m}'!C3", f"='{m}'!C3/{stud}", f"=Assumptions!{mc}{AR.get('Fee per student (blended)', 4)}" if AR else "",
                   f'=IFERROR(IF(D{i}<=C{i},"Not reachable on fees alone",ROUNDUP((B{i}-(\'{m}\'!C{n + 3}-\'{m}\'!C{len(COST_LINES) + 2}))/(D{i}-C{i}),0)),"")'])
    table(wb, "Break-even", ["Model", "Fixed Cost / yr", "Variable Cost / student", "Fee / student", "Break-even Students"], be, fill_rows=3,
          note="Year-1 basis. Fixed = all costs except mentor cost; variable = mentor cost per student; non-fee revenue offsets fixed cost. Assumption-driven.",
          widths={"Break-even Students": 30})
    ws = wb["Break-even"]
    for r in range(3, 6):
        for c in "BCD":
            ws[f"{c}{r}"].number_format = "#,##0"
    table(wb, "KPIs", ["KPI", "Year 1 Target", "Year 2 Target", "Year 3 Target", "Measurement Method"],
          [[k[0], *((k[1].split(" / ") + ["", ""])[:3] if " / " in k[1] else [k[1], k[1], k[1]]), k[3]] for k in pl["fin_kpi"]], fill_rows=20,
          widths={"KPI": 40, "Measurement Method": 30})
    return save(wb, "10_Three_Year_Financial_and_Operational_Model.xlsx")


# --------------------------------------------------------------------------- 11 roadmap
ROADMAP = [("First 30 days", a) for a in ("Complete initial benchmarking", "Identify academic programme structure",
           "Identify faculty and external experts", "Shortlist startup partners", "Develop initial curriculum")] + \
          [("Days 31–60", a) for a in ("Finalise course design", "Develop session plans", "Approach incubators and accelerators",
           "Identify international collaboration opportunities", "Develop student selection process")] + \
          [("Days 61–90", a) for a in ("Launch pilot cohort", "Conduct entrepreneurship orientation", "Begin problem discovery",
           "Establish student E-Cell", "Start mentor engagement")] + \
          [("Months 4–6", a) for a in ("Run MVP development", "Conduct customer validation", "Organise startup challenge",
           "Start pre-incubation", "Conduct first demo day")] + \
          [("Months 7–12", a) for a in ("Expand the programme", "Establish institutional partnerships",
           "Submit eligible startup accelerator applications", "Build an annual entrepreneurship calendar", "Evaluate the first cohort")]


def build_11():
    wb = Workbook()
    pl = opt("plan", {"road_owner": {}, "road_detail": {}, "calendar": [], "risks": [], "stages": [], "governance": [], "policies": [],
                      "team_roles": [], "infra": [], "inc_kpi": [], "journey": [], "pathways": [], "outcome_kpi": []})
    about_sheet(wb, "11 · Implementation Roadmap", "12-month launch plan plus the Phase 7 incubation model and Phase 9 student journey for the SKIPS School of Entrepreneurship & Venture Creation.",
                extra=[("", ""), ("Evidence level", "RECOMMENDATION. Dates assume approval in January 2027 and work starting 1 February 2027.")])
    table(wb, "Roadmap", ["#", "Window", "Activity", "Owner", "Start", "End", "Dependencies", "Deliverable", "Status", "% Done"],
          [[i, w, a, pl["road_owner"].get(w, ["", "", ""])[0], pl["road_owner"].get(w, ["", "", ""])[1], pl["road_owner"].get(w, ["", "", ""])[2],
            pl["road_detail"].get(a, ["", ""])[0], pl["road_detail"].get(a, ["", ""])[1], "Done" if a == "Complete initial benchmarking" else "Not started",
            1 if a == "Complete initial benchmarking" else 0] for i, (w, a) in enumerate(ROADMAP, 1)], fill_rows=len(ROADMAP) + 10,
          widths={"Activity": 42, "Deliverable": 35}, validations={"Status": ["Not started", "In progress", "Done", "Blocked"]},
          pct_col="% Done")
    table(wb, "Annual Calendar", ["Month", "Academic Activity", "Ecosystem Event", "Partner Activity", "Milestone"],
          [list(c) for c in pl["calendar"]] or [[m, "", "", "", ""] for m in ("Jul", "Aug", "Sep", "Oct", "Nov", "Dec", "Jan", "Feb", "Mar", "Apr", "May", "Jun")],
          fill_rows=12, widths={h: 34 for h in ("Academic Activity", "Ecosystem Event", "Partner Activity")},
          note="Event windows (SIH, Expand North Star, Price-Babson SEE, National Startup Day) recur annually – confirm dates each year.")
    table(wb, "Risks & Mitigation", ["Risk", "Likelihood", "Impact", "Mitigation", "Owner"], [list(r) for r in pl["risks"]],
          validations={"Likelihood": ["Low", "Medium", "High"], "Impact": ["Low", "Medium", "High"]}, fill_rows=20, widths={"Risk": 36, "Mitigation": 60})
    table(wb, "P7 Incubation Stages", ["Stage", "Who", "Duration", "Support", "Entry Criteria", "Equity / Terms", "Owner", "External Routes"],
          [list(x) for x in pl["stages"]], fill_rows=len(pl["stages"]), widths={h: 32 for h in ("Support", "Entry Criteria", "Equity / Terms", "External Routes")},
          note="Phase 7 – SKIPS incubation ecosystem (RECOMMENDATION). External routes refer to records in workbooks 02–04.")
    table(wb, "P7 Governance", ["Body", "Composition", "Meets", "Responsibilities"], [list(x) for x in pl["governance"]], fill_rows=len(pl["governance"]),
          widths={"Body": 34, "Composition": 50, "Responsibilities": 50})
    table(wb, "P7 Policies", ["Policy", "Recommended Rule", "Evidence Level"], [list(x) for x in pl["policies"]], fill_rows=len(pl["policies"]),
          widths={"Recommended Rule": 90})
    table(wb, "P7 Team & Infrastructure", ["Item", "Number / Model", "Scope", "Notes"],
          [list(x) for x in pl["team_roles"]] + [["", "", "", ""]] + [list(x) for x in pl["infra"]], fill_rows=len(pl["team_roles"]) + len(pl["infra"]) + 1,
          widths={"Item": 34, "Scope": 40, "Notes": 60})
    table(wb, "P7 Incubation KPIs", ["KPI", "Year 1", "Year 2", "Year 3"], [list(x) for x in pl["inc_kpi"]], fill_rows=len(pl["inc_kpi"]), widths={"KPI": 45})
    table(wb, "P9 Student Journey", ["Stage", "When", "Activities", "Student Output", "Success Measure"], [list(x) for x in pl["journey"]],
          fill_rows=len(pl["journey"]), widths={h: 36 for h in ("Activities", "Student Output", "Success Measure")},
          note="Phase 9 – student journey and outcome framework (RECOMMENDATION).")
    table(wb, "P9 Career Pathways", ["Pathway", "Description", "Programme Route"], [list(x) for x in pl["pathways"]], fill_rows=len(pl["pathways"]),
          widths={"Description": 55, "Programme Route": 40})
    table(wb, "P9 Outcome KPIs", ["KPI", "Year 1", "Year 2", "Year 3", "Evidence Source"], [list(x) for x in pl["outcome_kpi"]], fill_rows=len(pl["outcome_kpi"]),
          widths={"KPI": 50})
    return save(wb, "11_Implementation_Roadmap.xlsx")


# --------------------------------------------------------------------------- 14 sources + 00 tracker
def build_14(src):
    wb = Workbook()
    about_sheet(wb, "14 · Complete Research Sources & References", "Every source used in any deliverable. Rows are referenced by ID from other workbooks.")
    H = ["ID", "Title", "Organisation", "URL", "Type", "Used For", "Accessed", "Published", "Status", "Local Copy"]
    M = {"ID": "id", "Title": "title", "Organisation": "org", "URL": "url", "Type": "type", "Used For": "use",
         "Accessed": "accessed", "Published": "published", "Status": "status", "Local Copy": "local"}
    table(wb, "Source Directory", H, pick(src["records"], M, H), widths={"Title": 45, "URL": 50, "Used For": 35},
          link_cols=("URL",), validations={"Status": ["To verify", "Verified", "Broken link", "Superseded"]}, fill_rows=400)
    return save(wb, "14_Complete_Research_Sources_and_References.xlsx")


CHECKLIST = ["At least 100 unique academic institutions researched", "At least 50 unique startup programmes researched",
             "Official links captured", "Available syllabi and course documents downloaded or linked",
             "Session plans collected wherever publicly accessible", "India and Gujarat opportunities included",
             "Dubai and UAE opportunities researched", "Three programme durations fully developed",
             "MBA, PGDM, B.Tech and other disciplines accommodated", "Interdisciplinary projects included",
             "International partnerships prioritised", "Incubation and pre-incubation models designed",
             "Financial model prepared", "Assessment rubrics prepared", "Implementation roadmap prepared",
             "All deliverables accessible from the master dashboard"]


def region_counts(recs, key="region"):
    out = {}
    for r in recs:
        out[r.get(key, "")] = out.get(r.get(key, ""), 0) + 1
    return out


def verified(recs):
    return sum(1 for r in recs if r.get("status") in ("Verified", "Partially verified"))


def build_00(trk, inst, prg):
    wb = Workbook()
    about_sheet(wb, "00 · Research Progress Tracker", "Phase status, batch log, targets vs actuals and the quality checklist.")
    table(wb, "Phases", ["Stage", "Phase", "Name", "Status", "% Done", "Notes"],
          [[p["stage"], p["phase"], p["name"], p["status"], p["pct"] / 100, p["notes"]] for p in trk["phases"]],
          fill_rows=len(trk["phases"]), widths={"Name": 55, "Notes": 55},
          validations={"Status": ["Not started", "In progress", "Done", "Blocked"]}, pct_col="% Done")
    ws = wb["Phases"]
    for r in range(2, ws.max_row + 1):
        ws.cell(row=r, column=5).number_format = "0%"
    t = trk["targets"]
    rc = region_counts(inst["records"])
    vrc = region_counts([r for r in inst["records"] if r.get("status") in ("Verified", "Partially verified")])
    rows = [["Institutions (total)", t["institutions"], len(inst["records"]), verified(inst["records"])],
            ["  USA", t["usa"], rc.get("USA", 0), vrc.get("USA", 0)], ["  Europe", t["europe"], rc.get("Europe", 0), vrc.get("Europe", 0)],
            ["  India", t["india"], rc.get("India", 0), vrc.get("India", 0)], ["  Middle East", t["middle_east"], rc.get("Middle East", 0), vrc.get("Middle East", 0)],
            ["  Asia", t["asia"], rc.get("Asia", 0), vrc.get("Asia", 0)], ["  Australia/Canada/Other", t["other"], rc.get("Australia/Canada/Other", 0), vrc.get("Australia/Canada/Other", 0)],
            ["Startup programmes (total)", t["programmes"], len(prg["records"]), verified(prg["records"])]]
    ws = table(wb, "Targets vs Actuals", ["Measure", "Target", "Listed", "Verified", "Verified vs Target"],
               [r + [f"=IFERROR(D{i}/B{i},0)"] for i, r in enumerate(rows, 2)], fill_rows=len(rows), pct_col="Verified vs Target")
    for r in range(2, len(rows) + 2):
        ws.cell(row=r, column=5).number_format = "0%"
    table(wb, "Batch Log", ["Date", "Phase", "Batch", "Records Added", "Records Verified", "Notes"],
          [[b["date"], b["phase"], b["batch"], b["added"], b["verified"], b["notes"]] for b in trk.get("batch_log", [])], fill_rows=100,
          widths={"Notes": 70}, note="Records Verified counts Verified + Partially verified records.")
    table(wb, "Quality Checklist", ["#", "Check", "Status", "Evidence / Notes"],
          [[i, c, *trk.get("checklist", {}).get(str(i), ["Not met", ""])] for i, c in enumerate(CHECKLIST, 1)], fill_rows=len(CHECKLIST),
          widths={"Check": 60, "Evidence / Notes": 50}, validations={"Status": ["Not met", "Partly met", "Met"]})
    return save(wb, "00_Research_Progress_Tracker.xlsx")


# --------------------------------------------------------------------------- 12 proposal skeleton
PROPOSAL_SECTIONS = [("Executive summary", "Phase 10"), ("Vision and mission", "Phase 10"), ("Why entrepreneurship education matters", "Phase 1"),
                     ("Global academic benchmarking findings", "Phase 1"), ("Indian academic benchmarking findings", "Phase 1"),
                     ("Global startup programme findings", "Phase 2"), ("Recommended academic structure", "Phase 3"),
                     ("Three-month curriculum", "Phase 3"), ("Six-month curriculum", "Phase 3"), ("Three-trimester curriculum", "Phase 3"),
                     ("Interdisciplinary learning model", "Phase 4"), ("International collaboration strategy", "Phase 5"),
                     ("Gujarat startup ecosystem integration", "Phase 6"), ("Incubation centre model", "Phase 7"),
                     ("Faculty and mentor requirements", "Phase 7"), ("Infrastructure", "Phase 7"), ("Financial feasibility", "Phase 8"),
                     ("Implementation roadmap", "Phase 8"), ("Student outcome framework", "Phase 9"), ("Risks and mitigation", "Phase 10"),
                     ("Final recommendations", "Phase 10"), ("Complete references and source directory", "All phases")]


def build_12():
    from docx import Document
    from docx.shared import Pt, RGBColor
    doc = Document()
    st = doc.styles["Normal"]
    st.font.name, st.font.size = "Calibri", Pt(11)
    doc.add_heading("Establishing the SKIPS School of Entrepreneurship & Venture Creation", 0)
    doc.add_paragraph("Strategic proposal · SKIPS University, Ahmedabad, Gujarat · Research reference date: January 2027")
    p = doc.add_paragraph()
    prop = opt("plan", {"proposal": {}})["proposal"]
    r = p.add_run(f"Generated {TODAY} from the project research data. Facts cite records and sources in workbooks 01–04 and 14; "
                  "curriculum, scores, budgets and targets are RECOMMENDATIONS or ASSUMPTIONS. No partnership is claimed.")
    r.italic, r.font.color.rgb = True, RGBColor(0x5A, 0x62, 0x75)
    doc.add_heading("Contents", 1)
    for i, (s, _) in enumerate(PROPOSAL_SECTIONS, 1):
        doc.add_paragraph(f"{i}. {s}")
    for i, (s, ph) in enumerate(PROPOSAL_SECTIONS, 1):
        doc.add_page_break() if i in (1,) else None
        doc.add_heading(f"{i}. {s}", 1)
        if prop.get(s):
            for para in prop[s]:
                doc.add_paragraph(para, style="List Bullet" if len(prop[s]) > 1 else None)
            continue
        q = doc.add_paragraph().add_run(f"[Pending – to be written after {ph}.]")
        q.italic, q.font.color.rgb = True, RGBColor(0x99, 0x99, 0x99)
    path = ROOT / "12_Final_SKIPS_Entrepreneurship_Proposal.docx"
    doc.save(path)
    return path


# --------------------------------------------------------------------------- 13 dashboard
DELIVERABLES = [("00_Research_Progress_Tracker.xlsx", "Research progress tracker"),
                ("01_Global_University_Entrepreneurship_Benchmark.xlsx", "Global university benchmark"),
                ("02_Global_Accelerators_Incubators_and_Startup_Programs.xlsx", "Accelerators, incubators & programmes"),
                ("03_International_University_and_Ecosystem_Partnerships.xlsx", "International partnerships"),
                ("04_India_Gujarat_Startup_Ecosystem.xlsx", "India & Gujarat ecosystem"),
                ("05_Three_Month_Entrepreneurship_Curriculum.xlsx", "Programme A – 12 weeks"),
                ("06_Six_Month_Startup_Venture_Building_Curriculum.xlsx", "Programme B – 24 weeks"),
                ("07_Three_Trimester_Venture_Creation_Curriculum.xlsx", "Programme C – 3 trimesters"),
                ("08_Detailed_Session_Plans.xlsx", "Detailed session plans"),
                ("09_Assessment_and_Rubrics.xlsx", "Assessment & rubrics"),
                ("10_Three_Year_Financial_and_Operational_Model.xlsx", "3-year financial model"),
                ("11_Implementation_Roadmap.xlsx", "Implementation roadmap"),
                ("12_Final_SKIPS_Entrepreneurship_Proposal.docx", "Final strategic proposal"),
                ("14_Complete_Research_Sources_and_References.xlsx", "Sources & references"),
                ("15_SKIPS_Entrepreneurship_Master_Book.html", "Master Book (all chapters, HTML)"),
                ("15_SKIPS_Entrepreneurship_Master_Book.docx", "Master Book (all chapters, Word)"),
                ("16_Course_Plan_5_Credit_45_Sessions.html", "5-credit course: 45 session plans, labs, assignments, videos (HTML)"),
                ("16_Course_Plan_5_Credit_45_Sessions.xlsx", "5-credit course: 45 session plans (Excel for faculty)")]


def build_13(trk, inst, prg, ptn, eco, src):
    cur = opt("curriculum", {"weeks": []})
    payload = {"generated": TODAY, "tracker": trk, "institutions": inst["records"], "programmes": prg["records"],
               "partners": sorted([{**r, "score": ptn_score(r)} for r in ptn["records"]], key=lambda r: -(r["score"] or 0)),
               "weeks": [{k: w[k] for k in ("prog", "week", "title", "module", "output")} for w in cur["weeks"]],
               "ventures": opt("ventures", {"models": []})["models"], "top": opt("analysis", {"top": []})["top"],
               "proj": opt("plan", {"proj": {}})["proj"], "journey": opt("plan", {"journey": []})["journey"], "stages": opt("plan", {"stages": []})["stages"], "ecosystem": eco["records"], "sources": src["records"],
               "roadmap": [{"window": w, "activity": a} for w, a in ROADMAP],
               "update": {"last": (opt("update_log", {"runs": []})["runs"] or [{}])[-1], "issues": len(opt("update_log", {"open_issues": []})["open_issues"]),
                          "owners": opt("owners", {"chapters": []})["chapters"]},
               "checklist": [f"{c} — {trk.get('checklist', {}).get(str(i), ['Not met', ''])[0]}: {trk.get('checklist', {}).get(str(i), ['', ''])[1]}".rstrip(": ") for i, c in enumerate(CHECKLIST, 1)], "deliverables": [{"file": f, "label": l, "exists": (ROOT / f).exists()} for f, l in DELIVERABLES]}
    tpl = (ROOT / "_tools" / "dashboard_template.html").read_text(encoding="utf-8")
    tpl = tpl.replace("/*__CSS__*/", (ROOT / "_tools" / "ui_base.css").read_text(encoding="utf-8"))
    tpl = tpl.replace("/*__ICONS__*/", (ROOT / "_tools" / "ui_icons.js").read_text(encoding="utf-8"))
    data = json.dumps(payload, ensure_ascii=False).replace("</", "<\\/")
    out = ROOT / "13_Master_Research_Dashboard.html"
    out.write_text(tpl.replace("/*__DATA__*/null", data), encoding="utf-8")
    (ROOT / "index.html").write_text(tpl.replace("/*__DATA__*/null", data), encoding="utf-8")  # GitHub Pages entry page
    return out


# --------------------------------------------------------------------------- main
def main():
    inst, prg, ptn, eco, src, trk = (load(n) for n in ("institutions", "programmes", "partners", "ecosystem", "sources", "tracker"))
    for name, d in (("institutions", inst), ("programmes", prg)):
        names = [r.get("name", "").strip().lower() for r in d["records"]]
        dup = {n for n in names if names.count(n) > 1}
        if dup:
            sys.exit(f"Duplicate {name}: {dup}")
    made = [build_00(trk, inst, prg), build_01(inst), build_02(prg), build_03(ptn), build_04(eco), *build_curricula(),
            build_08(), build_09(), build_10(), build_11(), build_12(), build_14(src)]
    from build_book import build_book
    made += build_book()
    from build_course import build_course
    made += build_course()
    made.append(build_13(trk, inst, prg, ptn, eco, src))
    # project brief: static source page, copied fresh so it is never encrypted twice
    brief = ROOT / "_tools" / "brief_source.html"
    if brief.exists():
        (ROOT / "00_Project_Brief.html").write_text(brief.read_text(encoding="utf-8"), encoding="utf-8")
    from protect import protect_files
    protect_files([ROOT / f for f in ("index.html", "13_Master_Research_Dashboard.html",
                                      "15_SKIPS_Entrepreneurship_Master_Book.html", "00_Project_Brief.html",
                                      "16_Course_Plan_5_Credit_45_Sessions.html")])
    for p in made:
        print("built", p.name)


if __name__ == "__main__":
    main()
