---
name: linkedin-feed
description: Scrape the LinkedIn home feed (new tab in an existing Chrome window), capture up to ~100 posts with sponsored/organic classification, engagement metrics, permalinks, media links, latest 20 comments and an AI vision review of each post image; append to a daily tracker Excel and emit a per-run LLM summary JSON. Use when the user asks to scrape/monitor/summarize their LinkedIn feed, run the feed tracker, or set up a recurring feed review.
---

# LinkedIn Feed Tracker

Drives an already-running Chrome window via AppleScript `execute javascript` (no extra deps) to walk the LinkedIn home feed like a human, collect posts, and write everything into a daily Excel tracker plus a per-run summary JSON.

All paths below are relative to this skill's folder. For tool-call integration (Claude Desktop, Claude Code, Pi/qwen4, other MCP clients), use the MCP server in `mcp/server.py` — see the repo README.

## Prerequisites

1. Chrome running, signed into LinkedIn, with **View → Developer → "Allow JavaScript from Apple Events"** enabled.
2. Any Chrome window works — the script prefers a `https://mail.google.com` tab to locate the window and falls back to the front window.
3. macOS Automation permission for the invoking app to control Chrome.
4. `python3` with `openpyxl`.

## Usage

```bash
# 1. Open the feed in a new tab of the existing window; prints the window id
osascript scripts/open_feed_tab.scpt "https://www.linkedin.com/feed"

# 2. Full run (scroll + comments + media + Excel + manifest)
python3 scripts/linkedin_feed.py \
    --window-id <ID> --out-dir /tmp/li_feed

# Options
#   --max-scrolls 120     scroll budget per phase A
#   --no-comments         skip comment expansion (faster)
#   --xlsx-only           rebuild Excel + manifest from existing posts.json
#   (post cap is a hardcoded 100-post constructor default, not a CLI flag)
```

Cadence: run every 2 hours on demand. Each run appends to `{out-dir}/LinkedIn_Feed_Tracker.xlsx` (one row per post, keyed by Run Date). Reuse the same window id while it lives; if Chrome restarts, window ids change — re-run `open_feed_tab.scpt` and pass the new id.

## How it works (phases)

- **A — collect:** raise the window (background tabs are throttled), scroll `main#workspace` in human-paced increments (randomized 2–6 s pauses), collect posts anchored on `button[aria-label*="control menu"]` walked up to a container with a Comment button + actor link; dedupe by `componentkey` **and** urn; skip `container-` wrapper keys; stop at the 100-post cap or after 6 stalled steps.
- **B — comments:** click each post's Comment button, wait for settle, take the **latest 20** comments only (no endless expansion).
- **C — media:** download post images (`feedshare|videocover|dsocr|media-ember` srcs) to `{out-dir}/media/`.
- **D — Excel:** append rows: Run Date, Post Time, Type (Sponsored/Organic), Author, Author Link, Post Link, Post Content, Has Video, Media Links, Reactions, Comments, Reposts, Comment List, **AI Image Review**.
- **Vision review:** for each image in `vision_manifest.json`, the agent (vision model) reads the image and writes a review = *text mentioned (OCR of overlays/headlines)* + *what is literally depicted*, stored in `posts.json` as `aiReview` and written to the last Excel column.
- **Summary JSON:** after a run, the agent produces `{out-dir}/run_summary.json` (see below).

## Run summary JSON (per run)

```json
{
  "run": "2026-12-28T18:34",
  "posts": 101, "sponsored": 21, "organic": 80,
  "key_learnings": ["..."],
  "key_takeaways": ["..."],
  "impact_on_user": ["..."],
  "actions": [{"action": "...", "owner": "user", "by_when": "..."}]
}
```

Filter takeaways against the user's interests (customize this list to your own): (1) e-commerce + AI in e-comm/advertising, (2) GPU / AI infra / cloud, (3) LLM optimization / local LLM / context engineering / harness, (4) top US celebs / top AI company updates. Suggest new interest areas after each run.

## Anti-block pacing rules

- Hard cap ~100 posts per run (matches human attention, lowers detection risk).
- Randomized scroll deltas and 2–6 s pauses between scrolls/clicks; raise window before scrolling.
- Never hammer "Show more news" or reload in a loop; one feed batch per run is fine.
- Comments: expand once per post, take latest 20, move on.
- If the window id errors with "Invalid index", the window was closed/restarted — reopen the tab and pass the new id (do not retry the dead id).

## Known DOM facts (verify if LinkedIn re-ships)

- Scroll container: `main#workspace`. Posts are **not** 1:1 with `<section>`; use control-menu buttons as anchors.
- Permalink: `data-sdui-anchor-id` → `feed-header-urn:li:activity:<id>` → `https://www.linkedin.com/feed/update/urn:li:activity:<id>/` (present on some posts only).
- Sponsored: `/Promoted/i` match. Empty counts use zero-width space `\u200b`.
- Obfuscated SDUI class names change per build — never rely on them; use structural/semantic selectors.
- Videos are `blob:` internals — capture the cover image, not a video URL.
- The feed can cap at a small batch per page load until re-navigation; a fresh window/session usually delivers the full ~100.

## Outputs

- `{out-dir}/LinkedIn_Feed_Tracker.xlsx` — daily tracker (append across runs)
- `{out-dir}/posts.json` — full post records (incl. `aiReview`)
- `{out-dir}/vision_manifest.json` — posts with images
- `{out-dir}/media/` — downloaded images
- `{out-dir}/run_summary.json` — LLM summary for the run