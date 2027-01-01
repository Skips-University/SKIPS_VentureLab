"""Daily update routine for the SKIPS research project.

What it does (run by Windows Task Scheduler every day, or by hand):
  1. Checks every URL in institutions, programmes, partners, ecosystem and sources (HTTP status, generic User-Agent).
  2. Flags records whose research_date is older than owners.json "stale_days" (default 90) as due for re-verification.
  3. Writes the run summary and the open issues (with chapter + owner) to _data/update_log.json.
  4. Rebuilds every deliverable, the dashboard and the Master Book (python _tools/build.py).

It never changes research content: fixing a flagged record is the chapter owner's job (edit _data/*.json).

Usage:  python _tools/daily_update.py            full run
        python _tools/daily_update.py --no-links skip the link check (freshness + rebuild only)
"""
import json
import socket
import ssl
import subprocess
import sys
import urllib.error
import urllib.parse
import urllib.request
from concurrent.futures import ThreadPoolExecutor
from datetime import date, datetime
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "_data"
TODAY = date.today()
UA = "Mozilla/5.0 (compatible; ResearchLinkChecker/1.0)"  # generic: no personal or project details
URL_KEYS = ("website", "source_url", "app_url", "app_link", "syllabus_url", "sources")
FILES = {"institutions": "01", "programmes": "02", "partners": "03", "ecosystem": "04", "sources": "14"}
BLOCKED = {401, 403, 405, 406, 429, 999}  # site refuses bots: not counted as broken


def jload(p, default):
    return json.loads(p.read_text(encoding="utf-8")) if p.exists() else default


def jsave(p, obj):
    p.write_text(json.dumps(obj, indent=1, ensure_ascii=False), encoding="utf-8")


def check(url):
    try:
        return _check(urllib.parse.quote(url, safe=":/?#[]@!$&'()*+,;=%~"))
    except Exception as e:  # malformed URL or unexpected protocol error
        return 0, "error"


def _check(url):
    ctx = ssl.create_default_context()
    for method in ("HEAD", "GET"):
        try:
            req = urllib.request.Request(url, method=method, headers={"User-Agent": UA, "Accept": "*/*"})
            with urllib.request.urlopen(req, timeout=20, context=ctx) as r:
                return r.status, "ok"
        except urllib.error.HTTPError as e:
            if method == "HEAD" and e.code in (400, 403, 404, 405, 500, 501):
                continue  # many servers mishandle HEAD; retry with GET
            if e.code in BLOCKED:
                return e.code, "blocked"
            return e.code, "broken" if e.code in (404, 410) else "error"
        except (urllib.error.URLError, socket.timeout, ssl.SSLError, ConnectionError, OSError) as e:
            reason = str(getattr(e, "reason", e))
            if "getaddrinfo" in reason or "Name or service" in reason:
                return 0, "broken"  # domain no longer resolves
            if method == "HEAD":
                continue
            return 0, "unreachable"
    return 0, "unreachable"


def collect(owners):
    """Returns url -> list of (chapter, owner, record label) and the stale issues."""
    urls, stale = {}, []
    limit = owners.get("stale_days", 90)
    own = {c["ch"]: c for c in owners.get("chapters", [])}
    for fname, ch in FILES.items():
        recs = jload(DATA / f"{fname}.json", {"records": []})["records"]
        o = own.get(ch, {})
        who = o.get("owner_name") or o.get("owner_role", "")
        for r in recs:
            label = f'{r.get("id", "")} {r.get("name") or r.get("organisation") or r.get("title", "")}'.strip()
            for k in URL_KEYS + ("url",):
                for u in str(r.get(k) or "").split(" | "):
                    u = u.strip()
                    if u.startswith("http"):
                        urls.setdefault(u, []).append((ch, who, label))
            rd = r.get("research_date") or r.get("accessed")
            if fname != "sources" and rd:
                try:
                    age = (TODAY - datetime.strptime(rd[:10], "%Y-%m-%d").date()).days
                except ValueError:
                    continue
                if age > limit:
                    stale.append({"chapter": ch, "owner": who, "record": label,
                                  "issue": f"Due for re-verification (researched {rd[:10]}, {age} days ago)", "url": r.get("website", "")})
    return urls, stale


def main():
    no_links = "--no-links" in sys.argv
    owners = jload(DATA / "owners.json", {"chapters": []})
    log = jload(DATA / "update_log.json", {"_note": "Written by _tools/daily_update.py. Do not edit by hand.", "runs": [], "open_issues": []})
    status = jload(DATA / "link_status.json", {})
    urls, stale = collect(owners)
    prev_since = {(i["record"], i["issue"].split(" (")[0], i.get("url", "")): i.get("since", TODAY.isoformat()) for i in log.get("open_issues", [])}

    counts = {"ok": 0, "blocked": 0, "broken": 0, "error": 0, "unreachable": 0}
    issues = []
    if not no_links:
        with ThreadPoolExecutor(max_workers=16) as ex:
            results = dict(zip(urls, ex.map(check, urls)))
        for u, (code, res) in results.items():
            counts[res] += 1
            s = status.get(u, {})
            fails = s.get("fails", 0) + 1 if res in ("broken", "error", "unreachable") else 0
            status[u] = {"code": code, "result": res, "checked": TODAY.isoformat(), "fails": fails}
            # broken = report at once; temporary errors only after 3 consecutive failing days
            if res == "broken" or (res in ("error", "unreachable") and fails >= 3):
                for ch, who, label in urls[u][:3]:
                    issues.append({"chapter": ch, "owner": who, "record": label,
                                   "issue": f"Link {res} (HTTP {code or 'no response'}" + (f", {fails} days" if fails > 1 else "") + ")", "url": u})
        jsave(DATA / "link_status.json", status)
    issues += stale
    for i in issues:
        i["since"] = prev_since.get((i["record"], i["issue"].split(" (")[0], i.get("url", "")), TODAY.isoformat())
    issues.sort(key=lambda i: (i["chapter"], i["record"]))

    run = {"date": TODAY.isoformat(), "checked": 0 if no_links else len(urls),
           "broken": counts["broken"] + counts["error"] + counts["unreachable"], "stale": len(stale),
           "summary": ("link check skipped; " if no_links else
                       f'{counts["ok"]} ok, {counts["blocked"]} refuse automated checks (not broken), {counts["broken"]} broken, '
                       f'{counts["error"]} HTTP errors, {counts["unreachable"]} unreachable; ') + f"{len(issues)} open issues for owners"}
    log["runs"] = (log.get("runs", []) + [run])[-365:]
    log["open_issues"] = issues
    jsave(DATA / "update_log.json", log)
    print(json.dumps(run, ensure_ascii=False))

    r = subprocess.run([sys.executable, str(ROOT / "_tools" / "build.py")], cwd=ROOT, capture_output=True, text=True, encoding="utf-8")
    print(r.stdout[-2000:], r.stderr[-2000:])
    sys.exit(r.returncode)


if __name__ == "__main__":
    main()
