#!/usr/bin/env python3
"""Zero-dependency MCP (stdio) server for the linkedin-feed skill.

Exposes the feed scraper as tools callable from Claude Desktop, Claude Code,
Pi / qwen4 (local), or any MCP client. Speaks newline-delimited JSON-RPC 2.0
on stdin/stdout; diagnostics go to stderr.

Tools:
  open_feed_tab    open the LinkedIn feed in the user's Chrome; returns window id
  start_feed_run   launch the scraper detached (runs for minutes); returns pid + log
  get_run_status   posts count, scraper alive?, log tail
  get_run_summary  the run's summary JSON + vision manifest (agent-written files)

A full scrape takes several minutes, so runs are started detached and polled —
never blocked on inside a tool call.
"""
import json
import os
import subprocess
import sys

SKILL_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SCRIPTS = os.path.join(SKILL_DIR, "scripts")
SCRAPER = os.path.join(SCRIPTS, "linkedin_feed.py")
OPEN_TAB = os.path.join(SCRIPTS, "open_feed_tab.scpt")
PROTOCOL = "2024-11-05"

TOOLS = [
    {
        "name": "open_feed_tab",
        "description": "Open (or reuse) a LinkedIn feed tab in the user's running Chrome "
                       "window and return the Chrome window id needed by start_feed_run. "
                       "Requires Chrome signed into LinkedIn with 'Allow JavaScript from "
                       "Apple Events' enabled.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "url": {"type": "string", "description": "Tab URL (default: the LinkedIn feed)."},
            },
        },
    },
    {
        "name": "start_feed_run",
        "description": "Start a LinkedIn feed scrape in the background and return immediately "
                       "with the pid and log path. A full run takes several minutes; poll "
                       "get_run_status for progress. Appends to {out_dir}/LinkedIn_Feed_Tracker.xlsx.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "window_id": {"type": "integer", "description": "Chrome window id from open_feed_tab."},
                "out_dir": {"type": "string", "description": "Output directory (default: /tmp/li_feed)."},
                "max_scrolls": {"type": "integer", "description": "Scroll budget (default: 120)."},
                "max_posts": {"type": "integer", "description": "Hard post cap per run (default: 100)."},
                "no_comments": {"type": "boolean", "description": "Skip the comment pass (faster)."},
                "xlsx_only": {"type": "boolean", "description": "Rebuild Excel + manifest from existing posts.json."},
            },
            "required": ["window_id"],
        },
    },
    {
        "name": "get_run_status",
        "description": "Report whether a scrape is still running, how many posts were "
                       "collected so far, and the tail of the run log.",
        "inputSchema": {
            "type": "object",
            "properties": {"out_dir": {"type": "string", "description": "Output directory used for the run."}},
            "required": ["out_dir"],
        },
    },
    {
        "name": "get_run_summary",
        "description": "Return the run's summary JSON (run_summary.json) and the vision "
                       "manifest listing posts with images for AI review. run_summary.json "
                       "is written by the agent after a run; if missing, scrape the feed "
                       "and produce it per SKILL.md.",
        "inputSchema": {
            "type": "object",
            "properties": {"out_dir": {"type": "string", "description": "Output directory used for the run."}},
            "required": ["out_dir"],
        },
    },
]


def _read_json(path):
    try:
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return None


def _pid_alive(pid):
    try:
        os.kill(pid, 0)
        return True
    except OSError:
        return False


def tool_open_feed_tab(args):
    url = args.get("url") or "https://www.linkedin.com/feed"
    out = subprocess.run(["osascript", OPEN_TAB, url], capture_output=True, text=True, timeout=30)
    if out.returncode != 0:
        raise RuntimeError("open_feed_tab failed: %s" % (out.stderr.strip() or out.stdout.strip()))
    window_id = out.stdout.strip()
    return {"window_id": int(window_id) if window_id.isdigit() else window_id, "url": url}


def tool_start_feed_run(args):
    out_dir = args.get("out_dir") or "/tmp/li_feed"
    os.makedirs(out_dir, exist_ok=True)
    cmd = [sys.executable, SCRAPER, "--window-id", str(args["window_id"]), "--out-dir", out_dir]
    if args.get("max_scrolls"):
        cmd += ["--max-scrolls", str(args["max_scrolls"])]
    if args.get("max_posts"):
        cmd += ["--max-posts", str(args["max_posts"])]
    if args.get("no_comments"):
        cmd.append("--no-comments")
    if args.get("xlsx_only"):
        cmd.append("--xlsx-only")
    log_path = os.path.join(out_dir, "run.log")
    log = open(log_path, "a", encoding="utf-8")
    proc = subprocess.Popen(cmd, stdout=log, stderr=subprocess.STDOUT, start_new_session=True)
    with open(os.path.join(out_dir, ".run.pid"), "w", encoding="utf-8") as f:
        f.write(str(proc.pid))
    return {
        "pid": proc.pid,
        "log": log_path,
        "out_dir": out_dir,
        "note": "Run started in background; takes several minutes. Poll get_run_status.",
    }


def tool_get_run_status(args):
    out_dir = args["out_dir"]
    posts = _read_json(os.path.join(out_dir, "posts.json")) or []
    status = {
        "out_dir": out_dir,
        "running": False,
        "posts_so_far": len(posts),
        "xlsx_exists": os.path.exists(os.path.join(out_dir, "LinkedIn_Feed_Tracker.xlsx")),
        "summary_exists": os.path.exists(os.path.join(out_dir, "run_summary.json")),
        "log_tail": "",
    }
    pid_path = os.path.join(out_dir, ".run.pid")
    if os.path.exists(pid_path):
        try:
            status["running"] = _pid_alive(int(open(pid_path).read().strip()))
        except (OSError, ValueError):
            pass
    log_path = os.path.join(out_dir, "run.log")
    if os.path.exists(log_path):
        with open(log_path, "r", encoding="utf-8", errors="replace") as f:
            status["log_tail"] = "".join(f.readlines()[-15:])
    return status


def tool_get_run_summary(args):
    out_dir = args["out_dir"]
    summary = _read_json(os.path.join(out_dir, "run_summary.json"))
    manifest = _read_json(os.path.join(out_dir, "vision_manifest.json")) or []
    return {
        "run_summary": summary,
        "run_summary_note": None if summary else "run_summary.json missing — produce it per SKILL.md after the run.",
        "vision_manifest_count": len(manifest),
        "vision_manifest": manifest,
    }

HANDLERS = {
    "open_feed_tab": tool_open_feed_tab,
    "start_feed_run": tool_start_feed_run,
    "get_run_status": tool_get_run_status,
    "get_run_summary": tool_get_run_summary,
}


def handle(msg):
    method = msg.get("method")
    msg_id = msg.get("id")
    if method == "initialize":
        return {
            "protocolVersion": msg.get("params", {}).get("protocolVersion") or PROTOCOL,
            "capabilities": {"tools": {}},
            "serverInfo": {"name": "linkedin-feed", "version": "1.0.0"},
        }
    if method == "tools/list":
        return {"tools": TOOLS}
    if method == "tools/call":
        params = msg.get("params", {})
        name, args = params.get("name"), params.get("arguments") or {}
        handler = HANDLERS.get(name)
        if not handler:
            raise RuntimeError("unknown tool: %s" % name)
        try:
            result = handler(args)
            return {"content": [{"type": "text", "text": json.dumps(result, ensure_ascii=False)}], "isError": False}
        except Exception as e:  # surface as a tool error, keep the server alive
            return {"content": [{"type": "text", "text": json.dumps({"error": str(e)})}], "isError": True}
    if method == "ping":
        return {}
    if msg_id is not None:
        raise RuntimeError("unsupported method: %s" % method)
    return None  # notification


def main():
    for line in sys.stdin:
        line = line.strip()
        if not line:
            continue
        try:
            msg = json.loads(line)
            result = handle(msg)
        except Exception as e:
            print(json.dumps({"jsonrpc": "2.0", "id": None, "error": {"code": -32603, "message": str(e)}}), flush=True)
            continue
        if result is None:
            continue  # notification
        print(json.dumps({"jsonrpc": "2.0", "id": msg.get("id"), "result": result}), flush=True)


if __name__ == "__main__":
    main()