"""Builds the single Master Book from the generated workbooks, the proposal data, chapter owners and the update log.

Outputs: 15_SKIPS_Entrepreneurship_Master_Book.html (searchable, readable) and 15_SKIPS_Entrepreneurship_Master_Book.docx.
Run after build.py has produced the workbooks (build.py calls this at the end).
"""
import html
import json
from datetime import date
from pathlib import Path

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "_data"
TODAY = date.today().isoformat()
OUT = "15_SKIPS_Entrepreneurship_Master_Book"

CHAPTERS = [  # (chapter no, owner key, workbook)
    ("1", "00", "00_Research_Progress_Tracker.xlsx"),
    ("2", "01", "01_Global_University_Entrepreneurship_Benchmark.xlsx"),
    ("3", "02", "02_Global_Accelerators_Incubators_and_Startup_Programs.xlsx"),
    ("4", "03", "03_International_University_and_Ecosystem_Partnerships.xlsx"),
    ("5", "04", "04_India_Gujarat_Startup_Ecosystem.xlsx"),
    ("6", "05-07", "05_Three_Month_Entrepreneurship_Curriculum.xlsx"),
    ("7", "05-07", "06_Six_Month_Startup_Venture_Building_Curriculum.xlsx"),
    ("8", "05-07", "07_Three_Trimester_Venture_Creation_Curriculum.xlsx"),
    ("9", "08", "08_Detailed_Session_Plans.xlsx"),
    ("10", "09", "09_Assessment_and_Rubrics.xlsx"),
    ("11", "10", "10_Three_Year_Financial_and_Operational_Model.xlsx"),
    ("12", "11", "11_Implementation_Roadmap.xlsx"),
    ("13", "14", "14_Complete_Research_Sources_and_References.xlsx"),
]
SKIP_SHEETS = {"About", "UAE Focus"}
FORMULA_SHEETS = {"Model A - Pilot", "Model B - Medium", "Model C - Advanced", "3-Year Projection", "Break-even"}
DROP_COLS = {"Completeness"}
WIDE = 8  # tables wider than this are shown as record cards


def jload(name, default):
    p = DATA / name
    return json.loads(p.read_text(encoding="utf-8")) if p.exists() else default


def clean(v):
    if v is None:
        return ""
    if isinstance(v, float):
        return f"{v:,.2f}".rstrip("0").rstrip(".")
    s = str(v)
    return "(calculated in the workbook)" if s.startswith("=") else s


def read_sheet(ws):
    """Returns (note, headers, rows) with blank rows and dropped columns removed."""
    rows = [[c for c in r] for r in ws.iter_rows(values_only=True)]
    if not rows:
        return "", [], []
    note = ""
    if len(rows) > 1 and rows[0][0] and all(v is None for v in rows[0][1:]) and any(v is not None for v in rows[1][1:]):
        note, rows = str(rows[0][0]), rows[1:]
    hdr = [clean(h) for h in rows[0]]
    keep = [i for i, h in enumerate(hdr) if h and h not in DROP_COLS]
    body = []
    for r in rows[1:]:
        vals = [clean(r[i]) if i < len(r) else "" for i in keep]
        if sum(1 for v in vals if v and v != "(calculated in the workbook)") >= 2 or (len(vals) <= 2 and any(vals)):
            body.append(vals)
    return note, [hdr[i] for i in keep], body


def finance_tables():
    plan = jload("plan.json", {})
    proj = plan.get("proj", {})
    names = {"A": "Model A – Pilot", "B": "Model B – Medium", "C": "Model C – Advanced"}
    rows = []
    for m, yrs in proj.items():
        for y, (cost, rev, sur) in sorted(yrs.items()):
            rows.append([names.get(m, m), f"Year {y}", f"{cost/1e5:,.1f}", f"{rev/1e5:,.1f}", f"{sur/1e5:,.1f}"])
    return [("3-Year Projection (₹ lakh) – ASSUMPTION-driven",
             "Values from _data/plan.json. Workbook 10 holds the live formulas; change the Assumptions sheet there.",
             ["Model", "Year", "Total Cost", "Total Revenue", "Surplus / (Deficit)"], rows)]


def collect():
    owners = {c["ch"]: c for c in jload("owners.json", {"chapters": []})["chapters"]}
    chapters = []
    for no, okey, wbf in CHAPTERS:
        p = ROOT / wbf
        if not p.exists():
            continue
        wb = load_workbook(p, read_only=True)
        title = wbf[:-5].split("_", 1)[1].replace("_", " ")
        secs = []
        fin_done = False
        for ws in wb.worksheets:
            if ws.title in SKIP_SHEETS:
                continue
            if ws.title in FORMULA_SHEETS:
                if not fin_done:
                    secs += finance_tables()
                    fin_done = True
                continue
            note, hdr, body = read_sheet(ws)
            if note.startswith("View generated") or not hdr:
                continue
            secs.append((ws.title, note, hdr, body))
        wb.close()
        chapters.append({"no": no, "title": title, "file": wbf, "owner": owners.get(okey, {}), "sections": secs})
    return owners, chapters


# --------------------------------------------------------------------------- HTML
# Simple reader: a few plain-language sections, one screen at a time, programme cards with filters, global search.
E = lambda s: html.escape(str(s))

GROUPS = [  # key, nav label, icon, chapters (by no) shown as parts
    ("programmes", "Startup programmes", "🚀", ["3"]),
    ("universities", "Universities we studied", "🎓", ["2"]),
    ("partners", "International partners", "🌍", ["4"]),
    ("ecosystem", "India & Gujarat support", "📍", ["5"]),
    ("curriculum", "Courses we propose", "📚", ["6", "7", "8", "9", "10"]),
    ("plan", "Incubation, money & roadmap", "🗺️", ["11", "12"]),
    ("proposal", "Full proposal (text)", "📄", []),
    ("sources", "Sources", "🔗", ["13"]),
    ("updates", "Updates & owners", "🔄", ["1"]),
]
PART_LABEL = {"3": "Programmes", "2": "Universities", "4": "Partners", "5": "Ecosystem", "6": "Programme A · 12 weeks",
              "7": "Programme B · 24 weeks", "8": "Programme C · 3 trimesters", "9": "Session plans", "10": "Assessment",
              "11": "Money (3-year model)", "12": "Roadmap & incubation", "13": "All sources", "1": "Research progress"}
RENAME = {"Master Institution Database": "All universities", "Partner Database": "All partners", "Ecosystem Directory": "All schemes, incubators & investors",
          "Source Directory": "All sources", "Shortlist": "Ranked shortlist", "Top Opportunities for SKIPS": "Best picks for SKIPS",
          "Application Requirements": "How to apply", "Student Eligibility": "Who is eligible", "Institutional Partnerships": "University partnership routes",
          "YC-Similar Programmes": "Programmes similar to YC", "Research Gaps & Observations": "What we could not find"}
SKIP_IN_READER = {"Master Programme Directory", "What They Give & Invest In"}  # shown as programme cards instead


def build_html(owners, chapters, prop, log):
    prg = jload("programmes.json", {"records": []})["records"]
    bych = {c["no"]: c for c in chapters}
    groups = []
    for key, label, icon, nos in GROUPS:
        parts = []
        for no in nos:
            c = bych.get(no)
            if not c:
                continue
            sheets = [{"name": RENAME.get(n, n.replace("P7 ", "").replace("P9 ", "")), "note": nt, "hdr": h, "rows": r}
                      for n, nt, h, r in c["sections"] if n not in SKIP_IN_READER]
            best = [x for x in sheets if x["name"] == "Best picks for SKIPS"]
            sheets = best + [x for x in sheets if x not in best]
            if key == "updates":
                own = list(owners.values())
                sheets = [{"name": "Who updates what", "note": "Roles are recommendations. SKIPS adds names in _data/owners.json.",
                           "hdr": ["Chapter", "Owner (role)", "Owner (name)", "Backup", "How often", "What they do"],
                           "rows": [[f'{o["ch"]} · {o["title"]}', o["owner_role"], o.get("owner_name") or "To be named", o["backup"], o["frequency"], o["daily_task"]] for o in own]},
                          {"name": "Problems to fix", "note": "Found by the automatic daily check. The chapter owner fixes the record in _data/*.json.",
                           "hdr": ["Chapter", "Record", "Problem", "Link", "Since", "Owner"],
                           "rows": [[i.get("chapter", ""), i.get("record", ""), i.get("issue", ""), i.get("url", ""), i.get("since", ""), i.get("owner", "")] for i in log.get("open_issues", [])]},
                          {"name": "Daily check history", "note": "One line per automatic run (07:00 every day).",
                           "hdr": ["Date", "Links checked", "Problems", "Old records", "Summary"],
                           "rows": [[str(r.get(k, "")) for k in ("date", "checked", "broken", "stale", "summary")] for r in log.get("runs", [])[::-1]]}] + sheets
            parts.append({"label": PART_LABEL.get(no, c["title"]), "sheets": sheets})
        groups.append({"key": key, "label": label, "icon": icon, "parts": parts})
    keep = ("id", "name", "organisation", "country", "city", "region", "category", "website", "gives", "invests_in", "stage",
            "founder_elig", "student_elig", "portfolio", "app_url", "equity", "funding", "duration", "deadline", "fees", "format",
            "classification", "skips_path", "app_reqs", "selection", "curriculum", "mentorship", "alumni", "indian", "status", "research_date")
    n = lambda f: len(jload(f, {"records": []})["records"])
    cur = jload("curriculum.json", {"sessions": []})
    road = sum(len(s["rows"]) for g in groups if g["key"] == "plan" for p in g["parts"] for s in p["sheets"] if s["name"] == "Roadmap")
    head = {"programmes": (len(prg), "programmes"), "universities": (n("institutions.json"), "universities"),
            "partners": (n("partners.json"), "organisations"), "ecosystem": (n("ecosystem.json"), "schemes, incubators, investors"),
            "curriculum": (3, f"programmes · {len(cur.get('sessions', []))} sessions"), "plan": (3, f"budget models · {road} roadmap steps"),
            "sources": (n("sources.json"), "source links"), "updates": (len(log.get("open_issues", [])), "problems to fix")}
    for g in groups:
        g["n"], g["unit"] = head.get(g["key"], (0, ""))
    payload = {"built": TODAY, "groups": groups, "programmes": [{k: r.get(k, "") for k in keep} for r in prg],
               "proposal": prop, "runs": log.get("runs", [])[-1:], "issues": len(log.get("open_issues", []))}
    data = json.dumps(payload, ensure_ascii=False).replace("</", "<\\/")
    doc = READER.replace("/*DATA*/null", data)
    path = ROOT / f"{OUT}.html"
    path.write_text(doc, encoding="utf-8")
    return path


READER = r"""<!DOCTYPE html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>SKIPS Entrepreneurship – Master Book</title>
<style>
:root{--ink:#1c2230;--mute:#667085;--line:#e4e7ee;--bg:#f5f6f9;--card:#fff;--brand:#1f3a68;--acc:#e8891c;--soft:#eef2f8}
*{box-sizing:border-box}body{margin:0;font:16px/1.6 "Segoe UI",system-ui,Arial,sans-serif;color:var(--ink);background:var(--bg)}
a{color:var(--brand)}button{font:inherit;cursor:pointer}
header{position:sticky;top:0;z-index:20;background:var(--brand);color:#fff;display:flex;align-items:center;gap:16px;padding:10px 20px}
header .logo{font-weight:700;font-size:17px;white-space:nowrap;cursor:pointer}header .logo small{display:block;font-weight:400;opacity:.75;font-size:12px}
.sbox{flex:1;max-width:560px;position:relative}.sbox input{width:100%;padding:10px 14px;border-radius:10px;border:0;font-size:15px}
#results{position:absolute;top:46px;left:0;right:0;background:#fff;color:var(--ink);border-radius:10px;box-shadow:0 10px 30px #0003;max-height:70vh;overflow:auto;display:none}
#results div{padding:9px 14px;border-bottom:1px solid var(--line);cursor:pointer}#results div:hover{background:var(--soft)}#results small{color:var(--mute);display:block}
.layout{display:flex}
nav{width:250px;flex:none;padding:18px 12px;position:sticky;top:60px;height:calc(100vh - 60px);overflow:auto;background:#fff;border-right:1px solid var(--line)}
nav button{display:flex;gap:10px;align-items:center;width:100%;text-align:left;border:0;background:none;padding:10px 12px;border-radius:10px;font-size:15px;color:var(--ink)}
nav button:hover{background:var(--soft)}nav button.on{background:var(--brand);color:#fff}nav .cnt{margin-left:auto;font-size:12px;opacity:.7}
main{flex:1;min-width:0;padding:26px 34px 80px;max-width:1250px}
h1{font-size:26px;margin:0 0 4px}h2{font-size:19px;margin:26px 0 8px}.lead{color:var(--mute);margin:0 0 18px}
.pills{display:flex;flex-wrap:wrap;gap:8px;margin:12px 0}.pills button{border:1px solid var(--line);background:#fff;border-radius:999px;padding:6px 14px;font-size:14px}
.pills button.on{background:var(--acc);border-color:var(--acc);color:#fff}.pills.parts button.on{background:var(--brand);border-color:var(--brand)}
.note{background:#fff8ec;border-left:4px solid var(--acc);padding:8px 12px;border-radius:6px;font-size:14px;color:#5b4a2e;margin:8px 0 14px}
.tools{display:flex;flex-wrap:wrap;gap:10px;align-items:center;margin:10px 0 14px}.tools input,.tools select{padding:9px 12px;border:1px solid var(--line);border-radius:10px;font-size:14px;background:#fff}
.tools input{flex:1;min-width:220px}.tools input[type=checkbox]{flex:none;min-width:0;width:18px;height:18px}.tools label{display:flex;gap:8px;align-items:center;white-space:nowrap;font-size:14px}.count{color:var(--mute);font-size:14px}
.tw{overflow-x:auto;background:#fff;border:1px solid var(--line);border-radius:12px}table{border-collapse:collapse;width:100%;font-size:14px}
th,td{padding:9px 12px;text-align:left;vertical-align:top;border-bottom:1px solid var(--line)}th{background:var(--soft);font-weight:600;white-space:nowrap}
tr:last-child td{border-bottom:0}
.grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(360px,1fr));gap:14px}
.card{background:var(--card);border:1px solid var(--line);border-radius:14px;padding:16px 18px;display:flex;flex-direction:column;gap:8px}
.card h3{margin:0;font-size:17px}.card .sub{color:var(--mute);font-size:13.5px}
.tags{display:flex;gap:6px;flex-wrap:wrap}.tag{font-size:12px;background:var(--soft);color:var(--brand);padding:2px 9px;border-radius:999px}.tag.a{background:#e6f6ec;color:#17713a}
.kv{display:grid;grid-template-columns:118px 1fr;gap:4px 10px;font-size:14px;margin:0}.kv dt{color:var(--mute)}.kv dd{margin:0}
.btns{display:flex;gap:8px;margin-top:auto;padding-top:6px;flex-wrap:wrap}.btn{display:inline-block;padding:7px 14px;border-radius:9px;background:var(--brand);color:#fff;text-decoration:none;font-size:14px}
.btn.o{background:#fff;color:var(--brand);border:1px solid var(--brand)}details.more summary{cursor:pointer;color:var(--brand);font-size:14px}
details.more .kv{margin-top:8px}
.tiles{display:grid;grid-template-columns:repeat(auto-fill,minmax(210px,1fr));gap:14px;margin:18px 0}
.tile{background:#fff;border:1px solid var(--line);border-radius:14px;padding:16px;cursor:pointer;text-align:left}.tile:hover{border-color:var(--brand)}
.tile b{display:block;font-size:30px;color:var(--brand)}.tile span{color:var(--mute);font-size:14px}
.steps{display:grid;grid-template-columns:repeat(auto-fill,minmax(230px,1fr));gap:14px}.step{background:#fff;border:1px solid var(--line);border-radius:14px;padding:16px}
.legend span{display:inline-block;margin-right:14px;font-size:14px}.hl{background:#fff1a8}
.prop h3{margin:22px 0 6px;font-size:17px}.prop li{margin:4px 0}.empty{color:var(--mute);padding:20px;background:#fff;border-radius:12px;border:1px dashed var(--line)}
#menu{display:none;background:none;border:0;color:#fff;font-size:22px}
@media(max-width:860px){#menu{display:block}nav{position:fixed;left:0;top:60px;z-index:15;transform:translateX(-100%);transition:.2s;box-shadow:0 0 30px #0003}nav.open{transform:none}main{padding:18px}.grid{grid-template-columns:1fr}}
@media print{header,nav,.tools,.pills{display:none}main{padding:0}}
</style></head><body>
<header><button id="menu" aria-label="Menu">☰</button><div class="logo" onclick="go('start')">SKIPS Entrepreneurship · Master Book<small>SKIPS University, Ahmedabad</small></div>
<div class="sbox"><input id="q" placeholder="🔍 Search everything – e.g. Hub71, grant, Gujarat, pitch deck" autocomplete="off"><div id="results"></div></div></header>
<div class="layout"><nav id="nav"></nav><main id="main"></main></div>
<script>
const D=/*DATA*/null;
const $=s=>document.querySelector(s), esc=s=>String(s??"").replace(/[&<>"]/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;"}[c]));
const isUrl=v=>/^https?:\/\//.test(v||"");
const dom=u=>{try{return new URL(u).hostname.replace(/^www\./,"")}catch(e){return u}};
const val=v=>isUrl(v)?`<a href="${esc(v)}" target="_blank" rel="noopener">${esc(dom(v))} ↗</a>`:esc(v);
const S={g:"start",p:0,s:0,f:""};
const count=g=>g.n;

function nav(){ $("#nav").innerHTML=`<button data-g="start" class="${S.g==="start"?"on":""}">🏠 Start here</button>`+
  D.groups.map(g=>`<button data-g="${g.key}" class="${S.g===g.key?"on":""}">${g.icon} ${esc(g.label)}${g.key==="proposal"?"":`<span class="cnt">${count(g)}</span>`}</button>`).join("");
  document.querySelectorAll("nav button").forEach(b=>b.onclick=()=>{go(b.dataset.g);$("#nav").classList.remove("open")});}
function go(g,p=0,s=0,f=""){Object.assign(S,{g,p,s,f});nav();render();window.scrollTo(0,0);}

function render(){const m=$("#main");
  if(S.g==="start")return start(m);
  const g=D.groups.find(x=>x.key===S.g);
  if(g.key==="proposal")return proposal(m);
  let h=`<h1>${g.icon} ${esc(g.label)}</h1>`;
  if(g.key==="programmes")h+=`<p class="lead">Every programme with its website, what it gives, what it invests in, who can apply and its track record.</p>`;
  const tabs=[];if(g.key==="programmes")tabs.push({label:"All programmes",cards:true});
  if(g.parts.length>1)h+=`<div class="pills parts">${g.parts.map((p,i)=>`<button data-p="${i}" class="${i===S.p?"on":""}">${esc(p.label)}</button>`).join("")}</div>`;
  const part=g.parts[S.p]||{sheets:[]};const sheets=[...tabs,...part.sheets];
  if(sheets.length>1)h+=`<div class="pills">${sheets.map((s,i)=>`<button data-s="${i}" class="${i===S.s?"on":""}">${esc(s.name||s.label)}</button>`).join("")}</div>`;
  const sh=sheets[S.s]||sheets[0];
  m.innerHTML=h+`<div id="body"></div>`;
  m.querySelectorAll("[data-p]").forEach(b=>b.onclick=()=>go(S.g,+b.dataset.p,0));
  m.querySelectorAll("[data-s]").forEach(b=>b.onclick=()=>go(S.g,S.p,+b.dataset.s));
  if(!sh)return $("#body").innerHTML=`<div class="empty">Nothing here yet.</div>`;
  sh.cards?programmes($("#body")):sheet($("#body"),sh);}

function start(m){const t=D.groups.filter(g=>g.key!=="proposal");const r=D.runs[0]||{};
  m.innerHTML=`<h1>Welcome 👋</h1><p class="lead">Everything researched for setting up the <b>SKIPS School of Entrepreneurship & Venture Creation</b>, in one place. Updated automatically every morning (last built ${esc(D.built)}).</p>
  <div class="tiles">${t.map(g=>`<button class="tile" data-g="${g.key}"><b>${count(g).toLocaleString()}</b><span>${esc(g.unit)}</span><br><span><b style="display:inline;font-size:14px;color:var(--ink)">${g.icon} ${esc(g.label)}</b></span></button>`).join("")}</div>
  <h2>Where should I start?</h2><div class="steps">
   <div class="step"><b>🎓 Student or founder</b><p>Open <a href="#" data-go="programmes">Startup programmes</a> and tick <i>“Students can apply directly”</i>. Each card shows the website and an Apply button.</p></div>
   <div class="step"><b>👩‍🏫 Faculty</b><p>Open <a href="#" data-go="curriculum">Courses we propose</a>. Pick Programme A, B or C, then the weekly plan, session plans or assessment.</p></div>
   <div class="step"><b>🏛️ Director / management</b><p>Read the <a href="#" data-go="proposal">Full proposal</a>, then <a href="#" data-go="plan">Incubation, money & roadmap</a>.</p></div>
   <div class="step"><b>🔄 Chapter owner</b><p>Open <a href="#" data-go="updates">Updates & owners</a>, which lists ${D.issues} problems found by the daily check, with the owner of each.</p></div></div>
  <h2>How to read the information</h2><p class="legend"><span>✅ <b>Fact</b>: comes with a source link and date</span><span>💡 <b>Recommendation</b>: our proposal for SKIPS</span><span>🔢 <b>Assumption</b>: a planning number to replace with SKIPS actuals</span></p>
  <p class="lead">“(reported)” means the figure comes from news or a directory, not the official site, so check the website before acting. No partnership with any organisation is claimed.</p>`;
  m.querySelectorAll("[data-g]").forEach(b=>b.onclick=()=>go(b.dataset.g));
  m.querySelectorAll("[data-go]").forEach(a=>a.onclick=e=>{e.preventDefault();go(a.dataset.go)});}

function proposal(m){m.innerHTML=`<h1>📄 Full proposal</h1><p class="lead">The strategic proposal, section by section (same text as deliverable 12).</p>
  <div class="pills">${Object.keys(D.proposal).map((k,i)=>`<button data-j="${i}">${i+1}. ${esc(k)}</button>`).join("")}</div>
  <div class="prop card">${Object.entries(D.proposal).map(([k,v],i)=>`<h3 id="pp${i}">${i+1}. ${esc(k)}</h3><ul>${v.map(x=>`<li>${esc(x)}</li>`).join("")}</ul>`).join("")}</div>`;
  m.querySelectorAll("[data-j]").forEach(b=>b.onclick=()=>document.getElementById("pp"+b.dataset.j).scrollIntoView({behavior:"smooth",block:"start"}));}

const LBL={gives:"What they give",invests_in:"Invests in",stage:"Stage",founder_elig:"Who can apply",portfolio:"Track record"};
const MORE={equity:"Equity",funding:"Funding",duration:"Duration",deadline:"Deadline",fees:"Fees",format:"Format",student_elig:"Students",app_reqs:"What to submit",selection:"Selection",curriculum:"Activities",mentorship:"Mentorship",alumni:"Alumni",indian:"Indian students eligible",skips_path:"How SKIPS students use it",status:"Status",research_date:"Researched",id:"ID"};
function programmes(el){const P=D.programmes;const opts=(k)=>[...new Set(P.map(r=>r[k]).filter(Boolean))].sort();
  el.innerHTML=`<div class="tools"><input id="pf" placeholder="Filter programmes…" value="${esc(S.f)}"><select id="pr"><option value="">All regions</option>${opts("region").map(o=>`<option>${esc(o)}</option>`).join("")}</select>
  <select id="pc"><option value="">All types</option>${opts("category").map(o=>`<option>${esc(o)}</option>`).join("")}</select>
  <label><input type="checkbox" id="pa"> Students can apply directly</label><span class="count" id="pn"></span></div><div class="grid" id="pg"></div>`;
  const draw=()=>{const f=$("#pf").value.toLowerCase(),r=$("#pr").value,c=$("#pc").value,a=$("#pa").checked;
   const L=P.filter(x=>(!r||x.region===r)&&(!c||x.category===c)&&(!a||/\bA\b/.test(x.classification))&&(!f||Object.values(x).join(" ").toLowerCase().includes(f)));
   $("#pn").textContent=`${L.length} of ${P.length}`;
   $("#pg").innerHTML=L.map(x=>`<div class="card"><h3>${esc(x.name)}</h3><div class="sub">${esc(x.organisation)} · ${esc([x.city,x.country].filter(Boolean).join(", "))}</div>
    <div class="tags"><span class="tag">${esc(x.region)}</span><span class="tag">${esc(x.category)}</span>${/\bA\b/.test(x.classification)?'<span class="tag a">Students apply directly</span>':""}</div>
    <dl class="kv">${Object.entries(LBL).map(([k,l])=>`<dt>${l}</dt><dd>${esc(x[k]||"Not published")}</dd>`).join("")}</dl>
    <details class="more"><summary>More details</summary><dl class="kv">${Object.entries(MORE).filter(([k])=>x[k]).map(([k,l])=>`<dt>${l}</dt><dd>${val(x[k])}</dd>`).join("")}</dl></details>
    <div class="btns">${x.website?`<a class="btn" href="${esc(x.website)}" target="_blank" rel="noopener">🌐 Website</a>`:""}${x.app_url?`<a class="btn o" href="${esc(x.app_url)}" target="_blank" rel="noopener">Apply ↗</a>`:""}</div></div>`).join("")||`<div class="empty">No programme matches.</div>`;};
  ["pf","pr","pc","pa"].forEach(i=>$("#"+i).oninput=draw);draw();}

function sheet(el,sh){const wide=sh.hdr.length>7;
  el.innerHTML=(sh.note?`<div class="note">${esc(sh.note)}</div>`:"")+`<div class="tools"><input id="sf" placeholder="Filter this list…" value="${esc(S.f)}"><span class="count" id="sn"></span></div><div id="sb"></div>`;
  const draw=()=>{const f=$("#sf").value.toLowerCase();const R=sh.rows.filter(r=>!f||r.join(" ").toLowerCase().includes(f));
   $("#sn").textContent=`${R.length} of ${sh.rows.length}`;
   if(!sh.rows.length){$("#sb").innerHTML=`<div class="empty">No entries yet.</div>`;return}
   if(!wide){$("#sb").innerHTML=`<div class="tw"><table><thead><tr>${sh.hdr.map(h=>`<th>${esc(h)}</th>`).join("")}</tr></thead><tbody>${R.map(r=>`<tr>${r.map(v=>`<td>${val(v)}</td>`).join("")}</tr>`).join("")}</tbody></table></div>`;return}
   $("#sb").innerHTML=`<div class="grid">${R.map(r=>{const F=sh.hdr.map((h,i)=>[h,r[i]]).filter(([h,v])=>v&&!/^(ID|#|Rank|Resource ID)$/.test(h)&&!/^[A-Z]{3}-\d+$/.test(v));
     const title=F[0]?.[1]||"Record";const PL=/^(Country|City|Region|State)$/;const place=F.filter(([h])=>PL.test(h)).map(([,v])=>v);
     const rest=F.slice(1).filter(([h])=>!PL.test(h));const top=rest.slice(0,5),more=rest.slice(5);
     return `<div class="card"><h3>${esc(title)}</h3>${place.length?`<div class="sub">📍 ${esc([...new Set(place)].join(" · "))}</div>`:""}<dl class="kv">${top.map(([h,v])=>`<dt>${esc(h)}</dt><dd>${val(v)}</dd>`).join("")}</dl>
      ${more.length?`<details class="more"><summary>More details (${more.length})</summary><dl class="kv">${more.map(([h,v])=>`<dt>${esc(h)}</dt><dd>${val(v)}</dd>`).join("")}</dl></details>`:""}</div>`}).join("")}</div>`;};
  $("#sf").oninput=draw;draw();}

// global search across every list
const IDX=[];D.programmes.forEach(x=>IDX.push({t:Object.values(x).join(" ").toLowerCase(),l:x.name,w:"Startup programmes",go:["programmes",0,0,x.name]}));
D.groups.forEach(g=>g.parts.forEach((p,pi)=>p.sheets.forEach((s,si)=>s.rows.forEach(r=>{const off=g.key==="programmes"?1:0;
  const lab=r.find(v=>v&&!/^[A-Z]{3}-\d+$/.test(v)&&!/^\d+$/.test(v))||r[0];IDX.push({t:r.join(" ").toLowerCase(),l:lab,w:`${g.label} › ${g.parts.length>1?p.label+" › ":""}${s.name}`,go:[g.key,pi,si+off,lab]})}))));
$("#q").oninput=()=>{const q=$("#q").value.toLowerCase().trim(),box=$("#results");if(q.length<2){box.style.display="none";return}
  const hits=IDX.filter(x=>x.t.includes(q)).slice(0,40);
  box.innerHTML=hits.length?hits.map((h,i)=>`<div data-i="${i}">${esc(String(h.l).slice(0,90))}<small>${esc(h.w)}</small></div>`).join(""):`<div>No results</div>`;box.style.display="block";
  box.querySelectorAll("[data-i]").forEach(d=>d.onclick=()=>{const h=hits[+d.dataset.i];box.style.display="none";go(...h.go.slice(0,3),String(h.go[3]).slice(0,60))});};
document.addEventListener("click",e=>{if(!e.target.closest(".sbox"))$("#results").style.display="none"});
$("#menu").onclick=()=>$("#nav").classList.toggle("open");
nav();render();
</script></body></html>"""


# --------------------------------------------------------------------------- DOCX
def build_docx(owners, chapters, prop, log):
    from docx import Document
    from docx.enum.section import WD_ORIENT
    from docx.shared import Pt, RGBColor, Cm
    doc = Document()
    sec = doc.sections[0]
    sec.orientation = WD_ORIENT.LANDSCAPE
    sec.page_width, sec.page_height = sec.page_height, sec.page_width
    for m in ("left_margin", "right_margin", "top_margin", "bottom_margin"):
        setattr(sec, m, Cm(1.6))
    st = doc.styles["Normal"]
    st.font.name, st.font.size = "Calibri", Pt(9.5)
    grey = RGBColor(0x5A, 0x62, 0x75)

    def note(t):
        r = doc.add_paragraph().add_run(t)
        r.italic, r.font.color.rgb = True, grey

    def table(hdr, rows):
        if not rows:
            note("No rows.")
            return
        if len(hdr) <= WIDE:
            t = doc.add_table(rows=1, cols=len(hdr))
            t.style = "Light Grid Accent 1"
            for i, h in enumerate(hdr):
                t.rows[0].cells[i].text = h
            for r in rows:
                cs = t.add_row().cells
                for i, v in enumerate(r):
                    cs[i].text = v
            return
        for r in rows:
            p = doc.add_paragraph()
            p.add_run(" · ".join(v for v in r[:2] if v) or "Record").bold = True
            for h, v in zip(hdr[2:], r[2:]):
                if v:
                    q = doc.add_paragraph(style="List Bullet")
                    q.add_run(f"{h}: ").bold = True
                    q.add_run(v)

    doc.add_heading("SKIPS School of Entrepreneurship & Venture Creation – Master Book", 0)
    doc.add_paragraph(f"SKIPS University, Ahmedabad · Research reference date January 2027 · Built {TODAY}")
    note("Facts carry a source URL and date; curriculum, scores, budgets and targets are RECOMMENDATIONS or ASSUMPTIONS; no partnership is claimed. "
         "Regenerated automatically every day by _tools/daily_update.py.")
    doc.add_heading("Contents", 1)
    doc.add_paragraph("0. Chapter Owners & Daily Update Routine")
    doc.add_paragraph("A. Strategic Proposal")
    for ch in chapters:
        doc.add_paragraph(f"{ch['no']}. {ch['title']}")
    doc.add_page_break()
    doc.add_heading("0. Chapter Owners & Daily Update Routine", 1)
    doc.add_paragraph("A scheduled task runs _tools/daily_update.py every day: it checks every link, flags records older than the freshness "
                      "limit, logs the results to _data/update_log.json and rebuilds every deliverable and this book. Owners correct the data "
                      "in _data/*.json.")
    table(["Ch.", "Chapter", "Owner (role)", "Owner (name)", "Backup", "Frequency", "Daily task"],
          [[c["ch"], c["title"], c["owner_role"], c.get("owner_name") or "To be named", c["backup"], c["frequency"], c["daily_task"]] for c in owners.values()])
    runs = log.get("runs", [])[-14:][::-1]
    doc.add_heading("Daily run log (last 14 runs)", 2)
    table(["Date", "Links checked", "Broken", "Due re-verification", "Summary"],
          [[str(r.get(k, "")) for k in ("date", "checked", "broken", "stale", "summary")] for r in runs])
    doc.add_page_break()
    doc.add_heading("A. Strategic Proposal", 1)
    for i, (k, v) in enumerate(prop.items(), 1):
        doc.add_heading(f"A.{i} {k}", 2)
        for para in v:
            doc.add_paragraph(para, style="List Bullet" if len(v) > 1 else None)
    for ch in chapters:
        doc.add_page_break()
        doc.add_heading(f"{ch['no']}. {ch['title']}", 1)
        o = ch["owner"]
        note(f"Deliverable: {ch['file']} · Owner: {o.get('owner_role', '—')} · Update: {o.get('frequency', '—')}")
        for j, (name, nt, hdr, rows) in enumerate(ch["sections"], 1):
            doc.add_heading(f"{ch['no']}.{j} {name}", 2)
            if nt:
                note(nt)
            table(hdr, rows)
    path = ROOT / f"{OUT}.docx"
    doc.save(path)
    return path


def build_book():
    owners, chapters = collect()
    prop = jload("plan.json", {}).get("proposal", {})
    log = jload("update_log.json", {"runs": [], "open_issues": []})
    return [build_html(owners, chapters, prop, log), build_docx(owners, chapters, prop, log)]


if __name__ == "__main__":
    for p in build_book():
        print("built", p.name)
