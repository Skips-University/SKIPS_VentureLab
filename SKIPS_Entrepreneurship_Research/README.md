# SKIPS Entrepreneurship Research

Research project: *Establishing the SKIPS School of Entrepreneurship & Venture Creation* (SKIPS University, Ahmedabad). Research reference date: January 2027.

**Website:** https://skips-university.github.io/SKIPS_VentureLab/SKIPS_Entrepreneurship_Research/index.html
(locally: open `index.html`, the same page as `13_Master_Research_Dashboard.html`). The complete book is `15_SKIPS_Entrepreneurship_Master_Book.html` / `.docx`.

## How the project works
1. **Research data:** `_data/*.json` holds all research (institutions, programmes, partners, ecosystem, curriculum, plan). Every fact carries a source URL and date, and every URL is also listed in `sources.json`.
2. **Evidence levels:** Verified fact · Partially verified · Recommendation · Assumption. Nothing is filled in from memory, and no partnership is claimed.
3. **Build:** `python _tools/build.py` regenerates workbooks 00–11 and 14, the proposal (12), the dashboard (13 + `index.html`) and the Master Book (15). Don't edit generated files by hand.
4. **Daily check:** the Windows task `SKIPS_Research_Daily_Update` (07:00) runs `_tools/daily_update.py`. It tests every link, flags records older than 90 days, writes `_data/update_log.json` and rebuilds everything.
5. **Owners:** `_data/owners.json` assigns an owner role to each chapter. Owners fix flagged records in `_data/`, rebuild, then commit and push, and the website updates.

## Status
All 10 phases are done: 109 universities, 61 startup programmes, 19 partner candidates, 28 India/Gujarat entries, 3 curricula, incubation and financial model, roadmap, and 414 sources. See the "Research progress" section of the website.
