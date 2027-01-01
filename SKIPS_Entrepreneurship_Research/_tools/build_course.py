"""Deliverable 16: the 5-credit, 45-session course plan (HTML one-pager + Excel for faculty).
Data: _data/course5.json (made by _tools/content/course5.py)."""
import json
from pathlib import Path

from openpyxl import Workbook

from build import ROOT, TODAY, about_sheet, table, save

HTML = "16_Course_Plan_5_Credit_45_Sessions.html"
XLSX = "16_Course_Plan_5_Credit_45_Sessions.xlsx"
ROLE = {"pre": "Watch before class", "cls": "Show in class", "deep": "Go deeper"}


def build_course():
    src = ROOT / "_data" / "course5.json"
    if not src.exists():
        return []
    c = json.loads(src.read_text(encoding="utf-8"))
    c["built"] = TODAY
    tools = ROOT / "_tools"
    tpl = (tools / "course_template.html").read_text(encoding="utf-8")
    tpl = tpl.replace("/*__CSS__*/", (tools / "ui_base.css").read_text(encoding="utf-8"))
    tpl = tpl.replace("/*__ICONS__*/", (tools / "ui_icons.js").read_text(encoding="utf-8"))
    (ROOT / HTML).write_text(tpl.replace("/*__DATA__*/null", json.dumps(c, ensure_ascii=False).replace("</", "<\\/")), encoding="utf-8")

    m, S = c["meta"], c["sessions"]
    wb = Workbook()
    about_sheet(wb, f"16 · {m['title']}: 5-credit course plan (45 sessions)",
                "Complete course plan and session plans for a 5-credit entrepreneurship subject: 45 sessions of 100 minutes, with lesson flow, practicals, assignments, assessment, rubrics and verified video resources.",
                extra=[("", ""), ("Status", m["status"]), ("Credits / hours", m["hours"]), ("Session format", m["ltp"]), ("Audience", m["audience"]),
                       ("Videos", f"Confirmed through YouTube oEmbed (title + channel) on {c['verified']}. Links open on YouTube.")])
    table(wb, "Course Plan", ["Item", "Detail"],
          [["Course", m["title"]], ["Code", m["code"]], ["Credits", m["credits"]], ["Sessions", f"{m['sessions']} × {m['session_min']} min"], ["Weeks", m["weeks"]],
           ["Outcome", m["outcome"]], *[["Objective", o] for o in c["objectives"]], *[[co[0], f"{co[1]} ({co[2]})"] for co in c["cos"]],
           *[[u[0], f"{u[1]} · Sessions {u[2]} · {u[3]} · {u[4]}"] for u in c["units"]]], widths={"Item": 18, "Detail": 120}, fill_rows=0)
    table(wb, "Session Plans", ["#", "Week", "Unit", "Session title", "Type", "CO", "Bloom", "Learning objectives", "What to teach", "Opening hook",
                                "Lesson flow (100 min)", "Practical / lab", "Lab steps", "Lab output", "Tools & templates", "Assignment", "Exit ticket",
                                "Faculty notes", "India & Gujarat context", "Readings", "Videos (before class)", "Videos (in class)", "Videos (go deeper)"],
          [[s["no"], s["week"], s["unit"], s["title"], s["type"], s["co"], s["bloom"], "\n".join("• " + g for g in s["goals"]), "\n".join("• " + t for t in s["teach"]),
            s["hook"], "\n".join(f"{f[0]} min: {f[1]}" for f in s["flow"]), s["lab"], "\n".join(f"{i}. {x}" for i, x in enumerate(s["steps"], 1)), s["output"], s["tools"],
            (f"{s['asg'][0]} {s['asg'][1]}: {s['asg'][2]} Submit: {s['asg'][3]}. Due: {s['asg'][4]}." if s["asg"] else ""), s["exit"], s["tips"], s["india"],
            "\n".join(f"{r['title']} ({r['by']}) {r['url']}" for r in s["read"]),
            *["\n".join(f"{v['title']} | {v['channel']} | {v['url']}" for v in s["videos"] if v["role"] == k) for k in ("pre", "cls", "deep")]] for s in S],
          widths={"Session title": 30, "Learning objectives": 45, "What to teach": 55, "Lesson flow (100 min)": 50, "Lab steps": 50, "Assignment": 40,
                  "Readings": 45, "Videos (before class)": 45, "Videos (in class)": 45, "Videos (go deeper)": 45, "Faculty notes": 40, "India & Gujarat context": 40}, fill_rows=0)
    table(wb, "Lesson Flow", ["#", "Session title", "Time (min)", "Activity"],
          [[s["no"], s["title"], f[0], f[1]] for s in S for f in s["flow"]], widths={"Session title": 36, "Activity": 90}, fill_rows=0)
    table(wb, "Practicals", ["#", "Session title", "Practical", "Steps", "Output (lab record)", "Tools"],
          [[s["no"], s["title"], s["lab"], "\n".join(f"{i}. {x}" for i, x in enumerate(s["steps"], 1)), s["output"], s["tools"]] for s in S],
          widths={"Session title": 30, "Practical": 28, "Steps": 70, "Output (lab record)": 40, "Tools": 30}, fill_rows=0)
    table(wb, "Assignments", ["ID", "Set in session", "Title", "Task", "Submit", "Due"],
          [[s["asg"][0], s["no"], s["asg"][1], s["asg"][2], s["asg"][3], s["asg"][4]] for s in S if s["asg"]], widths={"Title": 32, "Task": 80, "Submit": 26}, fill_rows=0)
    table(wb, "Assessment", ["Type", "Component", "Marks", "What is assessed"], c["assessment"], widths={"Component": 40, "What is assessed": 80}, fill_rows=0)
    table(wb, "Rubrics", ["Rubric", "Criterion", "Beginning (1)", "Developing (2)", "Proficient (3)", "Exemplary (4)"],
          [[k, *r] for k, rows in c["rubrics"].items() for r in rows], widths={"Rubric": 24, "Criterion": 22, "Beginning (1)": 32, "Developing (2)": 32, "Proficient (3)": 32, "Exemplary (4)": 40}, fill_rows=0)
    table(wb, "Videos", ["Session", "Session title", "Use", "Video title", "Channel", "Length", "YouTube link"],
          [[s["no"], s["title"], ROLE[v["role"]], v["title"], v["channel"], v["len"], v["url"]] for s in S for v in s["videos"]],
          widths={"Session title": 30, "Video title": 50, "Channel": 24, "YouTube link": 44}, link_cols=("YouTube link",), fill_rows=0)
    table(wb, "Playlists", ["Playlist", "Channel", "How to use it", "Link"], [[p["title"], p["channel"], p["note"], p["url"]] for p in c["playlists"]],
          widths={"Playlist": 44, "Channel": 24, "How to use it": 60, "Link": 50}, link_cols=("Link",), fill_rows=0)
    table(wb, "Readings", ["Title", "Author / organisation", "Link", "Used in sessions"],
          [[r["title"], r["by"], r["url"], ", ".join(str(s["no"]) for s in S if any(x["key"] == r["key"] for x in s["read"]))] for r in c["resources"]] +
          [[b[0], b[1], b[3], b[2]] for b in c["books"]], widths={"Title": 44, "Author / organisation": 32, "Link": 50, "Used in sessions": 30}, link_cols=("Link",), fill_rows=0)
    return [ROOT / HTML, save(wb, XLSX)]
