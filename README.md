# 10XSkills

A portable collection of agent skills I use daily, shared so others can import them into
their own agent (Claude, ChatGPT, Qwen4/local, Pi, or any MCP client).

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

## Usage per agent

### Claude Desktop / Claude Code / Pi (qwen4 local) — as MCP tools

The `mcp/server.py` server exposes four tools over stdio MCP (no extra pip deps):

| Tool | Purpose |
|---|---|
| `open_feed_tab` | Open the feed tab, return the Chrome window id |
| `start_feed_run` | Launch the scrape detached (takes minutes), return pid + log |
| `get_run_status` | Posts collected so far, running?, log tail |
| `get_run_summary` | Run summary JSON + vision manifest |

**Claude Desktop** — add to `~/Library/Application Support/Claude/claude_desktop_config.json`:

```json
{
  "mcpServers": {
    "linkedin-feed": {
      "command": "python3",
      "args": ["/absolute/path/to/10XSkills/skills/linkedin-feed/mcp/server.py"]
    }
  }
}
```

**Claude Code** — install the skill and register the server:

```bash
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

## Cadence & safety

- Run on demand (~every 2 hours). Each run appends to `{out-dir}/LinkedIn_Feed_Tracker.xlsx`.
- Hard 100-post cap per run, randomized 2–6 s pauses — see the anti-block pacing rules in `SKILL.md`.
- Window ids change when Chrome restarts; re-run `open_feed_tab.scpt` and pass the new id.

## Adding a new skill

1. Create `skills/<skill-name>/` with a `SKILL.md` (YAML frontmatter: `name`, `description`) and a `scripts/` folder.
2. Keep everything self-contained and path-relative so the folder is portable.
3. Optionally add `mcp/server.py` if the skill benefits from tool-call integration.