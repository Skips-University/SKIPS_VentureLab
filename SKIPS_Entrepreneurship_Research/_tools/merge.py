"""Upsert a batch of records into a _data file and register their URLs as sources.

Usage: python _tools/merge.py institutions _data/batches/p1_b01.json
Records match on "id" if given, else on case-insensitive "name". New records get the next ID.
Every http URL in url-type fields is added to sources.json (deduplicated).
"""
import json
import sys
from datetime import date
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
URL_KEYS = ("website", "source_url", "syllabus_url", "app_url", "sources")
PHASE = {"institutions": "Phase 1", "programmes": "Phase 2", "partners": "Phase 5", "ecosystem": "Phase 6"}
nm = lambda r: r.get("name") or r.get("organisation", "")
PREFIX = {"institutions": "INS", "programmes": "PRG", "partners": "PTN", "ecosystem": "ECO"}


def main(target, batch_path):
    tpath = ROOT / "_data" / f"{target}.json"
    data = json.loads(tpath.read_text(encoding="utf-8"))
    batch = json.loads(Path(batch_path).read_text(encoding="utf-8"))
    recs = data["records"]
    by_name = {nm(r).lower(): r for r in recs if nm(r)}
    by_id = {r["id"]: r for r in recs}
    nxt = max(int(r["id"].split("-")[1]) for r in recs) + 1
    added = updated = 0
    for b in batch:
        b.setdefault("research_date", date.today().isoformat())
        cur = by_id.get(b.get("id")) or by_name.get(nm(b).lower())
        if cur:
            cur.update({k: v for k, v in b.items() if v not in ("", None)})
            updated += 1
        else:
            b["id"] = f"{PREFIX[target]}-{nxt:03d}"
            nxt += 1
            recs.append(b)
            by_name[nm(b).lower()] = b
            added += 1
    tpath.write_text(json.dumps(data, indent=1, ensure_ascii=False), encoding="utf-8")

    spath = ROOT / "_data" / "sources.json"
    src = json.loads(spath.read_text(encoding="utf-8"))
    known = {s["url"].rstrip("/") for s in src["records"]}
    snext = max(int(s["id"].split("-")[1]) for s in src["records"]) + 1
    new_src = 0
    for b in batch:
        urls = [b.get(k) for k in URL_KEYS] + [r.get("url") for r in b.get("resources", [])] + b.get("extra_urls", [])
        for u in urls:
            if u and u.startswith("http") and u.rstrip("/") not in known:
                src["records"].append({"id": f"SRC-{snext:03d}", "title": f"{nm(b)} – source", "org": nm(b),
                                       "url": u, "type": "Official web page", "use": f"{PHASE[target]} – {target}",
                                       "accessed": date.today().isoformat(), "published": "", "status": "Located via search"})
                known.add(u.rstrip("/"))
                snext += 1
                new_src += 1
    spath.write_text(json.dumps(src, indent=1, ensure_ascii=False), encoding="utf-8")
    print(f"{target}: +{added} new, {updated} updated, {len(recs)} total · sources +{new_src}, {len(src['records'])} total")


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
