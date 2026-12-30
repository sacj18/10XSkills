# 10XSkills

A portable collection of agent skills I use daily, shared so others can import them into
their own agent (Claude, ChatGPT, Qwen4/local, Pi, or any MCP client).

Sample run in Claude Desktop - https://claude.ai/share/0ee13b00-428a-4047-996a-5d7e6f2bd0a0

## Repo structure

```
10XSkills/
├── README.md
└── skills/
    └── linkedin-feed/          # one self-contained folder per skill
        ├── SKILL.md            # agent-agnostic spec: frontmatter + operating instructions
        ├── scripts/
        │   ├── linkedin_feed.py    # scraper (stdlib + openpyxl only)
        │   ├── open_feed_tab.scpt  # open feed tab, print Chrome window id
        │   ├── raise_window.scpt   # bring a window to front
        │   └── run_js.scpt         # execute JS in a tab by window id
        └── mcp/
            └── server.py       # zero-dependency MCP server exposing the scraper as tools
```

Each skill folder is self-contained: copy or symlink it into your agent's skills
directory and it works as-is. All paths inside `SKILL.md` are relative to the skill folder.

## Skills

### linkedin-feed

Scrapes your LinkedIn home feed from an already-running Chrome window (AppleScript
`execute javascript`, human-paced scrolling), classifies sponsored vs organic, captures
engagement metrics, permalinks, media, and the latest comments; appends to a daily Excel
tracker and emits a per-run summary JSON. Vision review of post images is done by the
host agent (it reads `vision_manifest.json`).

**Prerequisites (macOS only):**

1. Chrome running, signed into LinkedIn, with **View → Developer → "Allow JavaScript from Apple Events"** enabled.
2. macOS Automation permission for your agent app to control Chrome.
3. `python3` with `openpyxl` (`pip3 install openpyxl`).


### linkedin-d2c-leads

Finds **1st-degree** LinkedIn connections who lead e-commerce at **D2C/DTC brands**
(US + Europe), scrapes profile background, last 10 posts + permalinks, email (only if
publicly visible), follower/connection counts, top activity keywords, and public links
via one slow Google search per person (opened in a new tab), and exports to Excel.
Read-only, resumable, deliberately slow: 20–40 s between profiles and a **5-minute
pause every 20 profiles**. See `skills/linkedin-d2c-leads/SKILL.md`.

### brand-presence

Takes a brand list (e.g. from a previous D2C leads run's Excel) and checks brand
presence + distribution channels by running slow Google `site:` searches across
amazon, ebay, target, walmart, etsy and a general presence query; exports one Excel
row per brand. See `skills/brand-presence/SKILL.md`.

## Usage per agent

### Claude Desktop / Claude Code / Pi (qwen4 local) — as MCP tools

The `mcp/server.py` server exposes four tools over stdio MCP (no extra pip deps):

| Tool | Purpose |
|---|---|
| `open_feed_tab` | Open the feed tab, return the Chrome window id |
| `start_feed_run` | Launch the scrape detached (takes minutes), return pid + log |
| `get_run_status` | Posts collected so far, running?, log tail |
| `get_run_summary` | Run summary JSON + vision manifest |

**Claude Desktop**

1. Find your Python's full path with `which python3`. If you use a virtual environment, use its `.venv/bin/python` instead.
2. Check that `openpyxl` is installed for that same Python:

   ```bash
   /full/path/to/python3 -m pip show openpyxl
   ```

   If it isn't found, run `/full/path/to/python3 -m pip install openpyxl`. If pip reports `externally-managed-environment`, create a virtual environment and use its Python from here on:

   ```bash
   cd /absolute/path/to/10XSkills/skills/linkedin-feed
   python3 -m venv .venv
   .venv/bin/python -m pip install openpyxl
   ```

3. Test the server:

   ```bash
   /full/path/to/python3 /absolute/path/to/10XSkills/skills/linkedin-feed/mcp/server.py
   ```

   If it waits with no error, press `Ctrl+C`.
4. In Claude Desktop, open **Settings → Desktop app → Manage** (next to Extensions), scroll to **Local MCP servers** and click **Edit config**. On some managed devices this is under **Settings → Developer**. On macOS the file is `~/Library/Application Support/Claude/claude_desktop_config.json`.
5. Add the server, keeping any existing settings and servers:

```json
{
  "mcpServers": {
    "linkedin-feed": {
      "command": "/full/path/to/python3",
      "args": ["/absolute/path/to/10XSkills/skills/linkedin-feed/mcp/server.py"]
    }
  }
}
```

6. Quit Claude with **Cmd+Q** and reopen it.
7. Check that `linkedin-feed` shows as running and is switched on under the chat's **+** menu.

**Troubleshooting:** select the server under **Local MCP servers** to see its error and **View logs**. Common causes are a JSON typo, a wrong path, or `openpyxl` installed for a different Python.

**Claude Code** — install the skill and register the server:

```bash
find ~/.npm-global ~/.local /usr/local /opt/homebrew -name "claude" 2>/dev/null
echo 'export PATH="$HOME/.local/bin:$PATH"' >> ~/.zshrc
source ~/.zshrc
cp -R skills/linkedin-feed ~/.claude/skills/
claude mcp add linkedin-feed -- python3 /absolute/path/to/10XSkills/skills/linkedin-feed/mcp/server.py
```

**Pi / Qwen4 (local)** — skill + MCP server:

```bash
cp -R skills/linkedin-feed ~/.agents/skills/
pi mcp add linkedin-feed -- python3 /absolute/path/to/10XSkills/skills/linkedin-feed/mcp/server.py
```

Then ask your agent: *"run my LinkedIn feed tracker"* — it will open the feed tab,
start a run, poll status, and produce the summary per `SKILL.md`.

### ChatGPT / claude.ai (web) — prompt/reference only

Cloud chat products cannot execute local AppleScript/Python, so there is no tool-call
integration there. Use the skill folder as documentation: attach `SKILL.md` (or paste it)
so the model knows the workflow, and run the scripts on your machine via any local agent
(Claude Code, Pi, …). The `scripts/` + `mcp/` code is what makes the skill executable;
`SKILL.md` alone is the operating manual.

### Any other agent

Copy `skills/<name>/` into wherever your agent loads skills/prompts from, and point it at
`scripts/linkedin_feed.py --help` for the CLI. Any MCP client can use `mcp/server.py`
with the same stdio config as above.

## Cost & plan requirements

**No paid plan is needed to test the skill.** The scraper is local Python + AppleScript —
the only parts that need an AI model are the optional vision review and the run summary,
and even those can run on a free local model.

| Path | Paid plan needed? | Notes |
|---|---|---|
| Terminal (no AI at all) | ❌ Free | Run `open_feed_tab.scpt` + `linkedin_feed.py` directly from the command line. |
| Pi + Qwen4 local (Ollama) | ❌ Free | Fully local — no API keys or subscriptions. |
| Claude Desktop (MCP) | ❌ Generally free | Local stdio MCP servers were made available on all plans, incl. free; re-check at install time as Anthropic shifts connector features around. |
| Claude Code (MCP + skill) | ✅ Yes | Needs a paid plan (Pro/Max) or API credits — not included with free claude.ai. |
| ChatGPT (any plan) | ❌ Pointless | Cloud chat can't execute local AppleScript/Python — no plan helps; `SKILL.md` is reference-only there. |

## Cadence & safety

- Run on demand (~every 2 hours). Each run appends to `{out-dir}/LinkedIn_Feed_Tracker.xlsx`.
- Hard 100-post cap per run, randomized 2–6 s pauses — see the anti-block pacing rules in `SKILL.md`.
- Window ids change when Chrome restarts; re-run `open_feed_tab.scpt` and pass the new id.

## Adding a new skill

1. Create `skills/<skill-name>/` with a `SKILL.md` (YAML frontmatter: `name`, `description`) and a `scripts/` folder.
2. Keep everything self-contained and path-relative so the folder is portable.
3. Optionally add `mcp/server.py` if the skill benefits from tool-call integration.
