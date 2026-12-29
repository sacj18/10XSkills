#!/usr/bin/env python3
"""Scrape the LinkedIn home feed into a daily tracker Excel + JSON state.

Drives an already-running Chrome window via AppleScript `execute javascript`.
Opens (or reuses) a LinkedIn feed tab, scrolls the virtualized feed top-to-
bottom collecting every post, classifies sponsored vs organic, captures
engagement counts, post permalink (when the activity URN is exposed), media
image URLs, and best-effort comments.

Usage:
  python3 linkedin_feed.py --window-id 130597601 --out-dir /tmp/li_feed
  python3 linkedin_feed.py --window-id ... --no-comments      # skip comment pass
  python3 linkedin_feed.py --out-dir /tmp/li_feed --xlsx-only # rebuild Excel

State (resumable): {out-dir}/posts.json, media/, progress.log, vision_manifest.json
"""
import argparse, json, os, random, re, subprocess, sys, time
from urllib.request import urlopen, Request

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
RUN_JS = os.path.join(SCRIPT_DIR, "run_js.scpt")

# ---------- JS payloads (probed against LinkedIn's current SDUI feed) ----------

# Collect every post currently mounted in the virtualized feed.
# Post anchor = the "control menu" button; walk up until the container has a
# Comment button + an actor link. Stable id = the container's `componentkey`.
COLLECT_JS = """(function(){
  function text(el){ return (el.textContent||'').replace(/\\s+/g,' ').trim(); }
  var posts = [], seen = {};
  var diag = {url: location.href, controlMenus: 0, noContainer: 0,
    commentButtons: document.querySelectorAll('button[aria-label="Comment"]').length};
  var ctrls = Array.prototype.slice.call(document.querySelectorAll('button[aria-label*="control menu" i]'));
  diag.controlMenus = ctrls.length;
  ctrls.forEach(function(cm){
    var el = cm, cont = null;
    for (var d=0; d<30 && el; d++){
      // stop before a wrapper that spans several posts
      if (el.querySelectorAll('button[aria-label*="control menu" i]').length > 1) break;
      // keep climbing until the post element that carries the componentkey
      if (el.getAttribute('componentkey') && el.querySelector('button[aria-label="Comment"]') &&
          (el.querySelector('a[href*="/in/"]')||el.querySelector('a[href*="/company/"]'))) { cont = el; break; }
      el = el.parentElement;
    }
    if (!cont) { diag.noContainer++; return; }
    var ck = cont.getAttribute('componentkey') || '';
    if (!ck || seen[ck]) return;
    seen[ck] = 1;
    var full = text(cont);
    if (/^(Jobs based on|People you may know|Recommended for you|Adding profile|Courses|Everyone.?s sharing|Based on your activity|More from this|Similar jobs|Today.?s puzzle|Advertise with LinkedIn)/i.test(full)) return;
    var promoted = /Promoted/i.test(full);   // text concatenates without spaces, so no word-boundary anchors
    var actorLink='', actorName='';
    var als = cont.querySelectorAll('a[href*="/in/"], a[href*="/company/"]');
    for (var ai=0; ai<als.length; ai++){
      var at = (als[ai].textContent||'').replace(/\s+/g,' ').trim();
      at = at.replace(/\s*\u2022\s*\d+(st|nd|rd|th)\+?/i,'').trim();
      if (at){ actorName = at; actorLink = als[ai].href; break; }
    }
    if (!actorName && als.length){ actorLink = als[0].href; actorName = (als[0].getAttribute('aria-label')||'').replace(/^View\s+|'s profile$/g,'').trim(); }
    var urn='';
    var anch = cont.querySelector('[data-sdui-anchor-id*="urn:li:activity"]');
    if (anch){ var m = anch.getAttribute('data-sdui-anchor-id').match(/urn:li:activity:(\\d+)/); if(m) urn=m[1]; }
    var postLink = urn ? ('https://www.linkedin.com/feed/update/urn:li:activity:'+urn+'/') : '';
    var tm = full.match(/(\\d+[smhdw])\\s*\\u2022/) || full.match(/(\\d+\\s*(?:second|minute|hour|day|week)s?\\s*ago)/i) || full.match(/just now/i);
    var timeText = tm ? tm[1] : '';
    var body='', bodyLen=0;
    Array.prototype.forEach.call(cont.querySelectorAll('p'), function(p){
      var t = text(p);
      if (/followers|\\u2022\\s*Follow|^\\d+[smhdw]\\s*\\u2022|^\\s*$/.test(t)) return;
      if (t.length > bodyLen && t.length < 8000){ body=t; bodyLen=t.length; }
    });
    var media=[];
    Array.prototype.forEach.call(cont.querySelectorAll('img'), function(im){
      var s = im.currentSrc || im.src || '';
      if (/feedshare|videocover|dsocr|media-ember/i.test(s) && media.indexOf(s)<0) media.push(s);
    });
    var hasVideo = !!cont.querySelector('video') || /videocover/i.test(media.join(' '));
    var reactions='', comments='', reposts='';
    var rb = cont.querySelector('button[aria-label^="Reaction button"]');
    if (rb) reactions = (rb.textContent||'').replace(/[^\\d]/g,'');
    var cb = cont.querySelector('button[aria-label="Comment"]');
    if (cb) comments = (cb.textContent||'').replace(/[^\\d]/g,'');
    var rp = cont.querySelector('button[aria-label="Repost"]');
    if (rp) reposts = (rp.textContent||'').replace(/[^\\d]/g,'');
    posts.push({ck:ck, promoted:promoted, actorName:actorName, actorLink:actorLink, urn:urn,
      postLink:postLink, time:timeText, body:body, media:media, hasVideo:hasVideo,
      reactions:reactions, comments:comments, reposts:reposts});
  });
  var main = document.querySelector('main#workspace') || document.querySelector('main');
  return JSON.stringify({posts:posts, diag:diag,
    scrollH: main?main.scrollHeight:0, clientH: main?main.clientHeight:0,
    scrollY: main?main.scrollTop:0, ready: document.readyState});
})()"""

SCROLL_JS = """(function(){
  var m = document.querySelector('main#workspace') || document.querySelector('main');
  if (m) { m.scrollBy(0, Math.round(m.clientHeight * 0.85));
    return JSON.stringify({scrollTop:m.scrollTop, scrollH:m.scrollHeight, sel:'main'}); }
  window.scrollBy(0, 900);
  return JSON.stringify({scrollTop:window.scrollY, scrollH:document.body.scrollHeight, sel:'window'});
})()"""

TOP_JS = """(function(){
  var m = document.querySelector('main#workspace') || document.querySelector('main');
  if (m) m.scrollTo(0, 0); else window.scrollTo(0, 0);
  return 'top';
})()"""

# Click the Comment button of the post with componentkey CK (expands comments inline).
CLICK_COMMENTS_TMPL = """(function(){
  var ck = '%s';
  var ctrls = Array.prototype.slice.call(document.querySelectorAll('button[aria-label*="control menu" i]'));
  for (var i=0;i<ctrls.length;i++){
    var el=ctrls[i], cont=null;
    for (var d=0; d<30 && el; d++){
      if (el.getAttribute && el.getAttribute('componentkey')===ck){ cont=el; break; }
      el=el.parentElement;
    }
    if (cont){
      var cb = cont.querySelector('button[aria-label="Comment"]');
      if (cb){ cb.scrollIntoView({block:'center'}); cb.click(); return 'CLICKED'; }
      return 'NO_COMMENT_BTN';
    }
  }
  return 'POST_NOT_FOUND';
})()"""

# Read the comments currently rendered for the post with componentkey CK.
POLL_COMMENTS_TMPL = """(function(){
  var ck = '%s';
  function commentsIn(root){
    var opts = Array.prototype.slice.call(root.querySelectorAll('button[aria-label*="more options" i]'));
    var out = [], seen = {};
    opts.forEach(function(b){
      var el2=b;
      for (var k=0;k<3 && el2.parentElement;k++) el2=el2.parentElement;
      var t = (el2.innerText||'').replace(/\\s+/g,' ').trim();
      if (t && !seen[t]){ seen[t]=1; out.push(t.slice(0,300)); }
    });
    return out;
  }
  var ctrls = Array.prototype.slice.call(document.querySelectorAll('button[aria-label*="control menu" i]'));
  for (var i=0;i<ctrls.length;i++){
    var el=ctrls[i], cont=null;
    for (var d=0; d<30 && el; d++){
      if (el.getAttribute && el.getAttribute('componentkey')===ck){ cont=el; break; }
      el=el.parentElement;
    }
    if (cont){
      var c = commentsIn(cont);
      if (!c.length) c = commentsIn(document);
      return JSON.stringify({comments:c.slice(0,20)});
    }
  }
  return JSON.stringify({comments:[], note:'POST_NOT_FOUND'});
})()"""


class FeedScraper:
    def __init__(self, window_id, out_dir, xlsx, comments=True, max_scrolls=120, max_posts=100):
        self.window_id = window_id
        self.out_dir = out_dir
        self.xlsx = os.path.expanduser(xlsx)
        self.comments = comments
        self.max_scrolls = max_scrolls
        self.max_posts = max_posts
        os.makedirs(out_dir, exist_ok=True)
        self.media_dir = os.path.join(out_dir, "media")
        os.makedirs(self.media_dir, exist_ok=True)
        self.p_posts = os.path.join(out_dir, "posts.json")
        self.p_log = os.path.join(out_dir, "progress.log")
        self.p_manifest = os.path.join(out_dir, "vision_manifest.json")

    # ---------- helpers ----------
    def log(self, msg):
        line = time.strftime("%H:%M:%S ") + msg
        print(line, flush=True)
        with open(self.p_log, "a") as f:
            f.write(line + "\n")

    def run_js(self, js, timeout=90):
        path = os.path.join(self.out_dir, "_cur.js")
        with open(path, "w") as f:
            f.write(js)
        r = subprocess.run(["osascript", RUN_JS, path, str(self.window_id)],
                           capture_output=True, text=True, timeout=timeout)
        if r.returncode != 0:
            raise RuntimeError("osascript: " + r.stderr.strip()[:300])
        return r.stdout.strip()

    def raise_window(self):
        # Bring the scraping window to the front so Chrome does not throttle the
        # background tab (throttling stops the feed's infinite scroll from loading).
        scpt = os.path.join(SCRIPT_DIR, "raise_window.scpt")
        try:
            subprocess.run(["osascript", scpt, str(self.window_id)],
                           capture_output=True, text=True, timeout=30)
        except Exception as e:
            self.log("raise_window failed: %s" % str(e)[:100])

    @staticmethod
    def load(path):
        if os.path.exists(path):
            with open(path) as f:
                return json.load(f)
        return {}

    @staticmethod
    def save(path, data):
        tmp = path + ".tmp"
        with open(tmp, "w") as f:
            json.dump(data, f, indent=1)
        os.replace(tmp, path)

    # ---------- phase A: scroll + collect ----------
    def phase_a(self):
        posts = self.load(self.p_posts)
        self.raise_window()
        time.sleep(1.0)
        self.log("phase A: start, %d posts already in state" % len(posts))
        # make sure we are at the top
        try:
            self.run_js(TOP_JS)
            time.sleep(1.5)
        except Exception as e:
            self.log("phase A: top scroll failed: %s" % str(e)[:100])

        no_new_streak = 0
        prev_scroll_h = 0
        for step in range(self.max_scrolls):
            try:
                data = json.loads(self.run_js(COLLECT_JS))
            except Exception as e:
                if "Invalid index" in str(e):
                    raise RuntimeError("feed window %s is gone; reopen the feed tab" % self.window_id)
                self.log("phase A: collect error step %d: %s" % (step, str(e)[:150]))
                time.sleep(2)
                continue
            got = data.get("posts", [])
            new = 0
            for p in got:
                ck = p["ck"]
                if ck.startswith("container-"):
                    continue  # lazy-container wrapper, not a real post
                if ck not in posts:
                    posts[ck] = p
                    new += 1
                else:
                    # merge late-hydrating fields into an existing record
                    cur = posts[ck]
                    for k in ("actorName", "actorLink", "urn", "postLink", "time",
                              "reactions", "comments", "reposts"):
                        if not cur.get(k) and p.get(k):
                            cur[k] = p[k]
                    if p.get("media") and not cur.get("media"):
                        cur["media"] = p["media"]
                    if p.get("hasVideo"):
                        cur["hasVideo"] = True
                    if p.get("promoted"):
                        cur["promoted"] = True
                    if len(p.get("body", "")) > len(cur.get("body", "")):
                        cur["body"] = p["body"]
            self.log("phase A: step %d: %d mounted (%d new, %d total) scrollH=%d" %
                     (step, len(got), new, len(posts), data.get("scrollH", 0)))
            if not got:
                self.log("phase A: diag %s" % json.dumps(data.get("diag", {})))
            if len(posts) >= self.max_posts:
                self.log("phase A: reached %d-post cap, stopping" % self.max_posts)
                break
            if new == 0:
                no_new_streak += 1
            else:
                no_new_streak = 0
            # stop when the feed stops yielding new posts for several steps
            if no_new_streak >= 6:
                self.log("phase A: feed stalled, stopping at step %d" % step)
                break
            prev_scroll_h = data.get("scrollH", 0)
            self.save(self.p_posts, posts)
            try:
                self.run_js(SCROLL_JS)
            except Exception as e:
                self.log("phase A: scroll error: %s" % str(e)[:100])
            # human-like pacing: vary the dwell so the feed loads naturally
            time.sleep(1.6 + random.uniform(0.4, 1.6))
        self.save(self.p_posts, posts)
        self.log("phase A: done, %d unique posts" % len(posts))
        return posts

    # ---------- phase B: comments (best effort) ----------
    def phase_b(self, posts):
        if not self.comments:
            self.log("phase B: skipped (--no-comments)")
            return posts
        need = [ck for ck, p in posts.items()
                if p.get("comments") and p.get("comments") != "0" and not p.get("fetchComments")]
        self.log("phase B: %d posts want comments" % len(need))
        self.run_js(TOP_JS)
        time.sleep(1.5)
        done = set()
        for step in range(self.max_scrolls):
            # scroll down a bit and click any not-yet-done post that is mounted
            try:
                self.run_js(SCROLL_JS)
            except Exception:
                pass
            time.sleep(1.0)
            data = json.loads(self.run_js(COLLECT_JS))
            mounted = {p["ck"] for p in data.get("posts", [])}
            progressed = False
            for ck in need:
                if ck in done or ck not in mounted:
                    continue
                if posts[ck].get("fetchComments"):
                    done.add(ck)
                    continue
                try:
                    res = self.run_js(CLICK_COMMENTS_TMPL % ck)
                except Exception as e:
                    self.log("phase B: click error %s: %s" % (ck[:12], str(e)[:80]))
                    continue
                time.sleep(1.6)
                try:
                    poll = json.loads(self.run_js(POLL_COMMENTS_TMPL % ck))
                    cs = poll.get("comments", [])
                except Exception:
                    cs = []
                posts[ck]["fetchComments"] = True
                posts[ck]["commentList"] = cs
                done.add(ck)
                progressed = True
                self.log("phase B: %s -> %d comments (%s)" % (ck[:12], len(cs), res))
                self.save(self.p_posts, posts)
                if len(done) >= len(need):
                    break
            if len(done) >= len(need):
                break
            if not progressed and not (mounted - done):
                # nothing mounted that we still need
                no_new_streak = getattr(self, "_b_streak", 0) + 1
                self._b_streak = no_new_streak
                if no_new_streak >= 5:
                    self.log("phase B: settled, stopping")
                    break
            else:
                self._b_streak = 0
        self.save(self.p_posts, posts)
        got = sum(1 for p in posts.values() if p.get("commentList"))
        self.log("phase B: done, %d posts have comments" % got)
        return posts

    # ---------- phase C: download media ----------
    def phase_c(self, posts):
        self.log("phase C: downloading media images")
        n = 0
        for ck, p in posts.items():
            media = p.get("media", [])
            if not media:
                continue
            paths = []
            for i, url in enumerate(media[:4]):
                fname = "%s_%d.img" % (ck[:16], i)
                fpath = os.path.join(self.media_dir, fname)
                if not os.path.exists(fpath):
                    try:
                        req = Request(url, headers={"User-Agent": "Mozilla/5.0"})
                        with urlopen(req, timeout=20) as r, open(fpath, "wb") as f:
                            f.write(r.read())
                        n += 1
                    except Exception as e:
                        self.log("phase C: download fail %s: %s" % (url[:60], str(e)[:80]))
                        continue
                paths.append(fpath)
            p["mediaFiles"] = paths
        self.save(self.p_posts, posts)
        self.log("phase C: downloaded %d images" % n)
        return posts

    # ---------- phase D: Excel ----------
    def phase_d(self, posts):
        from openpyxl import Workbook, load_workbook
        from openpyxl.styles import Font
        from openpyxl.utils import get_column_letter

        headers = ["Run Date", "Post Time", "Type", "Author", "Author Link", "Post Link",
                   "Post Content", "Has Video", "Media Links", "Reactions", "Comments",
                   "Reposts", "Comment List", "AI Image Review"]
        if os.path.exists(self.xlsx):
            wb = load_workbook(self.xlsx)
            ws = wb.active
            if ws.max_row == 1 and ws.cell(row=1, column=1).value is None:
                ws = wb.active
        else:
            wb = Workbook()
            ws = wb.active
        ws.title = "Feed"
        if ws.cell(row=1, column=1).value != "Run Date":
            for i, h in enumerate(headers, 1):
                ws.cell(row=1, column=i, value=h)
            for c in ws[1]:
                c.font = Font(bold=True)
        link_font = Font(color="0563C1", underline="single")
        run_date = time.strftime("%Y-%m-%d")

        def add_link(cell, url):
            if url:
                cell.hyperlink = url
                cell.value = url
                cell.font = link_font

        for ck, p in posts.items():
            ptype = "Sponsored" if p.get("promoted") else "Organic"
            r = ws.max_row + 1
            ws.append([run_date, p.get("time", ""), ptype, p.get("actorName", ""),
                       p.get("actorLink", ""), p.get("postLink", ""), p.get("body", "")[:32000],
                       "Yes" if p.get("hasVideo") else "No",
                       " | ".join(p.get("media", [])[:4]),
                       p.get("reactions", ""), p.get("comments", ""), p.get("reposts", ""),
                       " || ".join(p.get("commentList", [])[:20])[:32000], p.get("aiReview", "")])
            add_link(ws.cell(row=r, column=5), p.get("actorLink", ""))
            add_link(ws.cell(row=r, column=6), p.get("postLink", ""))

        for i, w in enumerate([12, 10, 11, 26, 40, 45, 70, 9, 50, 10, 9, 8, 60, 50], 1):
            ws.column_dimensions[get_column_letter(i)].width = w
        ws.freeze_panes = "A2"
        wb.save(self.xlsx)
        self.log("phase D: saved %s (%d rows)" % (self.xlsx, ws.max_row - 1))

    # ---------- vision manifest ----------
    def write_manifest(self, posts):
        man = []
        for ck, p in posts.items():
            if p.get("mediaFiles"):
                man.append({"ck": ck, "actor": p.get("actorName", ""),
                            "type": "Sponsored" if p.get("promoted") else "Organic",
                            "body": p.get("body", "")[:400], "files": p["mediaFiles"]})
        with open(self.p_manifest, "w") as f:
            json.dump(man, f, indent=1)
        self.log("manifest: %d posts with images -> %s" % (len(man), self.p_manifest))


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--window-id", type=int, required=True, help="Chrome window id to drive")
    ap.add_argument("--out-dir", default="/tmp/li_feed")
    ap.add_argument("--xlsx", default=None, help="daily tracker xlsx (default {out-dir}/LinkedIn_Feed_Tracker.xlsx)")
    ap.add_argument("--no-comments", action="store_true")
    ap.add_argument("--max-scrolls", type=int, default=120)
    ap.add_argument("--max-posts", type=int, default=100, help="hard post cap per run (default 100)")
    ap.add_argument("--xlsx-only", action="store_true")
    a = ap.parse_args()

    xlsx = a.xlsx or os.path.join(a.out_dir, "LinkedIn_Feed_Tracker.xlsx")
    s = FeedScraper(a.window_id, a.out_dir, xlsx, comments=not a.no_comments, max_scrolls=a.max_scrolls, max_posts=a.max_posts)

    if a.xlsx_only:
        posts = s.load(s.p_posts)
        if not posts:
            sys.exit("no posts.json in %s -- run a full scrape first" % a.out_dir)
        s.phase_d(posts)
        s.write_manifest(posts)
        return

    posts = s.phase_a()
    posts = s.phase_b(posts)
    posts = s.phase_c(posts)
    s.phase_d(posts)
    s.write_manifest(posts)
    s.log("ALL DONE")


if __name__ == "__main__":
    main()