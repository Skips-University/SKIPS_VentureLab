# SKIPS Entrepreneurship Research

Research project: *Establishing the SKIPS School of Entrepreneurship & Venture Creation*. Research reference date: January 2027.

Start here: open `13_Master_Research_Dashboard.html` in a browser.

## How the project works
- `_data/*.json` holds all the research data. Every row starts as `Queued` and becomes `Verified` only after someone checks it against an official source. That source is also recorded in `sources.json`.
- `python _tools/build.py` rebuilds every workbook (00–11, 14), the proposal skeleton (12) and the dashboard (13) from that data.
- Don't edit the generated files by hand. A rebuild overwrites them. Enter research in `_data/`, then rebuild.
- Put downloaded syllabi, handbooks and policies under `Source_Documents/`. Record each local path in the "Downloadable Resources & Links" sheet.

## Evidence levels
Each entry is marked with one of four levels: Verified fact · Reasonable interpretation · Recommendation · Unavailable publicly. No field is filled in from memory.

## Stage status
Stage 1 (infrastructure) is done. Next is Stage 2: Phase 1 academic benchmarking (100+ institutions). See `00_Research_Progress_Tracker.xlsx`.
