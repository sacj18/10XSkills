---
name: linkedin-d2c-leads
description: Find 1st-degree LinkedIn connections who lead e-commerce at D2C/DTC brands in the US and Europe, scrape their profile, last 10 posts + links, email (if public), follower/connection counts, top activity keywords, and public links via a slow Google search per person, and export to Excel. Use when the user asks to find D2C/e-commerce leadership leads from their 1st-degree network, or to run the D2C leads tracker.
---

# LinkedIn D2C Leads

Finds **1st-degree** connections whose headline/current role shows e-commerce
leadership at a **D2C/DTC brand** (US + Europe locations), visits each profile
and recent-activity page, does one **Google search per person in a new tab**
for public links, and writes one Excel row per lead.

Drives an already-running Chrome window via AppleScript `execute javascript`
(`run_js.scpt` runs JS in the last tab of the front window). Read-only —
never clicks Connect/Follow or anything mutating.

## Prerequisites

1. Chrome running, signed into LinkedIn, **View → Developer → "Allow
   JavaScript from Apple Events"** enabled, and macOS Automation permission
   for your agent app.
2. `pip3 install --user openpyxl`
3. Don't disturb Chrome's last tab mid-run.

## Anti-block pacing (do NOT shorten)

- 10–16 s per search page with a scroll pass; 6–12 s between keyword pages.
- Profiles: patient 200 px / 700 ms scroll to mount the experience card,
  20–40 s between profiles.
- **5-minute pause after every 20 profiles** (`--break-every 20`,
  `--break-secs 300`).
- Google lookups: 15–30 s per query in a dedicated new tab (closed after),
  10–20 s between people.
- Runs resume from state — interrupted runs pick up where they stopped.

## Usage

```bash
S=scripts/linkedin_d2c_leads.py   # relative to this skill folder

# 1) discover + filter only — review the pool first
python3 $S --discover-only --out-dir /tmp/li_d2c

# 2) test run: first 5 profiles
python3 $S --limit 5 --out-dir /tmp/li_d2c --xlsx /tmp/li_d2c/test5.xlsx

# 3) full run (same out-dir resumes; skips done profiles)
python3 $S --out-dir /tmp/li_d2c --xlsx ~/Desktop/LinkedIn_D2C_Leads.xlsx

# 4) rebuild Excel only from existing state
python3 $S --out-dir /tmp/li_d2c --xlsx ~/Desktop/LinkedIn_D2C_Leads.xlsx --xlsx-only
```

Long runs: launch with `nohup ... &` and poll `progress.log` in the out-dir.
A full run is ~2–4 min per profile plus the 5-min pauses — budget hours.

## Filtering (tunable via flags)

- **Network**: search URL uses `network=["F"]` — 1st-degree only; any other
  degree found is dropped.
- **Seniority** (`--include-re`): vp/chief/c-to/president/head/director/founder/
  owner/manager/…
- **Domain** (`--commerce-re`): e-commerce, DTC/D2C, direct-to-consumer, brand,
  retail, category, CPG… BOTH regexes must hit headline + current line.
- **Location**: must match the built-in US + Europe regex (countries, metro
  areas, "EMEA"/"Europe").
- **Exclude** (`--exclude-re`): marketplaces (amazon, walmart, target, etsy,
  ebay, …) and agency/consulting/recruiting firms, checked against the
  **current** employer only.

"D2C brand vs. vendor/SaaS" is a heuristic on the company name — the Excel is
a review queue, not ground truth. Spot-check companies before outreach.

## Output columns

Name, Profile Link, Current Role, Location, Profile Background (About),
Current Company, Current Company URL, Email, Last 10 Posts, Post Links,
Top Keywords, Followers, Connections, Other Public Links.

- **Email**: only what's publicly visible — `mailto:` links or an email in
  About/experience text. LinkedIn hides most emails; blank is normal.
- **Post Links**: `linkedin.com/feed/update/urn:li:activity:<id>` built by
  zipping the activity page's rehydration-payload URNs with rendered cards
  (fallback: the activity page URL when counts mismatch).
- **Top Keywords**: most frequent meaningful words over the person's
  rendered posts + comments (stopwords removed).
- **Other Public Links**: up to 15 non-LinkedIn URLs from one Google query
  per person: `"<name>" "<company>" -site:linkedin.com`, opened in a new tab
  and closed afterwards.

## State & resume

`{out-dir}/candidates.json`, `profiles.json`, `progress.log`. Profile records
carry `googleDone` so Google lookups also resume. `--xlsx-only` rebuilds the
workbook with no browsing.

## Append mode + redundancy (no duplicate profiles)

- If `--xlsx` already exists, runs **append** to it: existing rows are kept,
  new leads are added below, and profiles whose URL is already in the
  **Profile Link** column are skipped at both the candidate-filter stage and
  the row-write stage (logged as `redundancy: N already in ...`).
- Point `--xlsx` at `~/Desktop/LinkedIn_D2C_Leads.xlsx` on every run so all
  batches accumulate in one sheet; a fresh out-dir is safe — the workbook is
  the source of truth for what has been scraped.

## How it works (LinkedIn DOM knowledge — probed Dec 2025)

- People search: `search/results/people/?keywords=<kw>&network=["F"]`,
  10 cards/page, `&page=N`. Cards are `a[href*="/in/"]` with `<p>`s:
  name+degree ("• 1st"), headline, location, `Current:` line.
- Profile: name is an `h2`; top card is the first `<section>`; current company
  is the line after `Contact info`; About has a "… more" expander to click.
- Experience card lazy-mounts into `[id^=profileCardsExperience]` only when
  `<main>` (the real scroll container) is scrolled slowly; a fast jump often
  leaves a permanent skeleton.
- Activity: `/in/<slug>/recent-activity/all/`; post permalinks come from the
  rehydration `<script>` payload (`urn:li:activity:<id>`), zipped 1:1 with
  cards found via `button[aria-label*="control menu"]`. Verify
  `urnCount == len(posts)` before trusting links.
- If extraction starts returning empty, re-probe the JS payloads
  (SEARCH_JS / PROFILE_JS / EXP_JS / ACT_JS / GOOGLE_JS) before suspecting
  the account.

## Verification

- `--discover-only` prints the filtered pool — sanity-check before a long run.
- `progress.log` shows per-profile `exp=N posts=M`; `exp=0` usually means the
  experience card didn't mount (retry that profile) or a UI change.
- After a run, spot-check 2–3 Excel rows against the live profiles.