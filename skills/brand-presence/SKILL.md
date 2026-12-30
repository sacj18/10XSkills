---
name: brand-presence
description: Check where a list of brands (e.g. from a previous LinkedIn D2C leads run) is actually sold by running slow Google site: searches across amazon, ebay, target, walmart, etsy and a general presence check, and export brand presence + distribution channels to Excel. Use when the user asks to check brand presence, distribution channels, or retail availability for a list of brands.
---

# Brand Presence

Takes brand names — from a previous run's Excel (`--brands-xlsx` +
`--column`), a txt file, or `--brands "A,B"` — and for each brand runs one
Google query per channel:

| Channel | Query |
|---|---|
| General | `"<brand>"` |
| Amazon | `site:amazon.com "<brand>"` |
| eBay | `site:ebay.com "<brand>"` |
| Target | `site:target.com "<brand>"` |
| Walmart | `site:walmart.com "<brand>"` |
| Etsy | `site:etsy.com "<brand>"` |

A channel counts as "present" when the SERP returns organic links. The
output Excel has one row per brand: per-channel yes/no + result counts,
**Distribution Channels Found**, top result URLs, and notes (errors,
consent walls).

## Prerequisites

Chrome running with a Google-logged-out-or-consent-accepted profile (the
script only reads SERPs). `pip3 install --user openpyxl`. macOS Automation
permission for your agent app.

## Anti-block pacing (do NOT shorten)

- 12–25 s per query, 10–20 s between brands' channels.
- 3–5 min pause every 10 queries (`--break-every 10 --break-secs 240`).
- Google is the most block-prone target; if you see consent walls or empty
  SERPs repeatedly, stop and wait longer (`--delay-lo/--delay-hi` up).
- Runs resume from `{out-dir}/brands.json`.

## Usage

```bash
S=scripts/brand_presence.py   # relative to this skill folder

# brands from a previous LinkedIn D2C leads run
python3 $S --brands-xlsx ~/Desktop/LinkedIn_D2C_Leads.xlsx \
    --column "Current Company" --out-dir /tmp/li_brands \
    --xlsx ~/Desktop/Brand_Presence.xlsx

# or from a txt file / inline list
python3 $S --brands-file brands.txt --out-dir /tmp/li_brands
python3 $S --brands "Glossier,Ruggable" --out-dir /tmp/li_brands

# rebuild Excel only (no browsing)
python3 $S --out-dir /tmp/li_brands --xlsx ~/Desktop/Brand_Presence.xlsx --xlsx-only
```

Long runs: `nohup ... &` and poll `progress.log`. Budget ~1.5–2 min per
brand (6 queries + pacing + pauses).

## Notes / limits

- `site:amazon.com` only sees the US domain; brand pages on amazon.de/.co.uk
  may be missed — treat "no" as "not found on this domain", not proof of
  absence.
- Google may show a consent wall or CAPTCHA for automated traffic; the script
  records `consent wall` in that cell instead of guessing. Verify manually.
- Brand names with generic words ("Peak", "Bloom") produce noisy SERPs —
  review the Top Result Links column.