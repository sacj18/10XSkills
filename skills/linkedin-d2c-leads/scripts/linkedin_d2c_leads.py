#!/usr/bin/env python3
"""LinkedIn D2C leads: find 1st-degree connections who lead e-commerce at
D2C/DTC brands (US + Europe), scrape profile + recent activity + Google
public-link lookup, and write an Excel workbook.

Drives an already-running Chrome window via AppleScript `execute javascript`
(run_js.scpt runs JS in the LAST TAB of the front window). Google lookups
open a NEW TAB per person (then close it), as requested.

Pacing is deliberately slow (human-like): 10-16 s per search page,
patient 200px/700ms profile scrolling, 20-40 s between profiles, and a
~5-minute pause after every 20 profiles (--break-every 20). Do not shorten.

Usage:
  # discover + filter only (no profile visits)
  python3 linkedin_d2c_leads.py --discover-only --out-dir /tmp/li_d2c

  # test run (first 5 profiles)
  python3 linkedin_d2c_leads.py --limit 5 --out-dir /tmp/li_d2c \
      --xlsx /tmp/li_d2c/d2c_test5.xlsx

  # full run (same out-dir resumes / skips done profiles)
  python3 linkedin_d2c_leads.py --out-dir /tmp/li_d2c \
      --xlsx ~/Desktop/LinkedIn_D2C_Leads.xlsx

  # rebuild Excel only (no browsing)
  python3 linkedin_d2c_leads.py --out-dir /tmp/li_d2c --xlsx ... --xlsx-only

State files (resumable): {out-dir}/candidates.json, profiles.json, progress.log
"""
import argparse, json, os, random, re, subprocess, time
from collections import Counter
from urllib.parse import quote

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
RUN_JS = os.path.join(SCRIPT_DIR, "run_js.scpt")

# ---------- JS payloads ----------

# People-search result cards (flagship-web UI). Keeps degree for filtering.
SEARCH_JS = """(function(){
  var out={cards:[],total:''};
  var tm=document.body.innerText.match(/([\\d,]+)\\s+Results?/i);
  out.total=tm?tm[1]:'';
  var seen={};
  document.querySelectorAll('a[href*="/in/"]').forEach(function(a){
    var ps=a.querySelectorAll('p');
    if(ps.length<2)return;
    var h=(a.href||'').split('?')[0];
    if(!/\\/in\\/[^/?]+\\/?$/.test(h))return;
    if(seen[h])return;
    var p0=ps[0].textContent||'';
    var dm=p0.match(/\\u2022\\s*(1st|2nd|3rd\\+?)/);
    if(!dm)return;
    seen[h]=1;
    out.cards.push({url:h,
      name:p0.replace(/\s*\u2022\s*(1st|2nd|3rd\+?)\s*$/,'').trim(),
      degree:dm[1],
      headline:(ps[1].textContent||'').trim(),
      location:ps[2]?(ps[2].textContent||'').trim():'',
      current:(function(){for(var j=0;j<ps.length;j++){var t=(ps[j].textContent||'').trim();if(t.indexOf('Current:')===0)return t;}return ps[3]?(ps[3].textContent||'').trim():'';})()});
  });
  return JSON.stringify(out);
})()"""

ABOUT_CLICK_JS = """(function(){
  var card=null;
  document.querySelectorAll('section').forEach(function(s){
    var h=s.querySelector('h2');
    if(h&&h.textContent.trim()==='About'&&!card)card=s;
  });
  if(!card)return 'no about';
  var btn=card.querySelector('[data-testid=expandable-text-button]');
  if(btn){btn.click();return 'expanded';}
  return 'no button';
})()"""

# Profile top card + about + company link + mailto. Name is an h2.
PROFILE_JS = """(function(){
  var out={url:location.href};
  var name='';
  document.querySelectorAll('h2').forEach(function(h){
    var t=h.textContent.trim();
    if(!name&&t&&t.indexOf('notification')<0)name=t;
  });
  if(!name){var m=document.title.match(/^(.*?)\\s*\\|\\s*LinkedIn$/);name=m?m[1]:'';}
  out.name=name;
  var secs=document.querySelectorAll('section');
  out.topLines=secs.length?secs[0].innerText.split('\\n').map(function(s){return s.trim();}).filter(function(s){return s;}).slice(0,20):[];
  out.companyLinks=[];
  if(secs.length){secs[0].querySelectorAll('a[href*="/company/"]').forEach(function(a){
    var h=(a.getAttribute('href')||'').split('?')[0];
    if(h&&out.companyLinks.indexOf(h)<0)out.companyLinks.push(h);});}
  out.mailtos=[];
  document.querySelectorAll('a[href^="mailto:"]').forEach(function(a){
    var h=a.getAttribute('href').slice(7);
    if(h&&out.mailtos.indexOf(h)<0)out.mailtos.push(h);});
  var aboutCard=null;
  document.querySelectorAll('section').forEach(function(s){
    var h=s.querySelector('h2');
    if(h&&h.textContent.trim()==='About'&&!aboutCard)aboutCard=s;
  });
  out.about=aboutCard?aboutCard.textContent.replace(/\\s+/g,' ').trim():'';
  return JSON.stringify(out);
})()"""

# Experience card DOM events (lazy-mounts only on slow <main> scroll).
EXP_JS = """(function(){
  var card=null;
  document.querySelectorAll('[id^=profileCardsExperience]').forEach(function(e){
    if((e.textContent||'').length>10)card=e;
  });
  if(!card)return JSON.stringify({ok:false});
  var out=[];
  var walker=document.createTreeWalker(card,NodeFilter.SHOW_ELEMENT,null,false);
  var n;
  while(n=walker.nextNode()){
    var tag=n.tagName.toLowerCase();
    if(tag==='li'){
      var ps=[];
      n.querySelectorAll(':scope p').forEach(function(p){
        ps.push(p.textContent.replace(/\\s+/g,' ').trim());
      });
      var comp=n.querySelector('a[href*="\\/company\\/"]');
      out.push({t:'li',ps:ps,href:comp?comp.getAttribute('href').split('?')[0]:''});
    }else if(tag==='p'){
      var inli=false,e=n;
      while(e&&e!==card){if(e.tagName==='LI'){inli=true;break;}e=e.parentElement;}
      if(!inli)out.push({t:'p',text:n.textContent.replace(/\\s+/g,' ').trim()});
    }
  }
  return JSON.stringify({ok:true,events:out});
})()"""

SCROLL_PATIENT_JS = "(function(){var m=document.querySelector('main');if(!m)return 'nomain';m.scrollTo(0,0);var y=0;function step(){y+=200;m.scrollTo(0,y);if(y<m.scrollHeight+400){setTimeout(step,700);}else{m.scrollTo(0,m.scrollHeight);}}step();return 'ok';})()"
SCROLL_MAIN_JS = "(function(){var m=document.querySelector('main');if(m)m.scrollTo(0,m.scrollHeight);return 'ok';})()"

ACT_CLICK_JS = """(function(){
  var n=0;
  document.querySelectorAll('[data-testid=expandable-text-button]').forEach(function(b){b.click();n++;});
  return 'clicked '+n;
})()"""

ACT_JS = """(function(){
  var best='';
  document.querySelectorAll('script').forEach(function(s){
    var t=s.textContent||'';
    if(t.indexOf('urn:li:activity')>=0&&t.length>best.length)best=t;
  });
  var urns=[];var re=/urn:li:activity:(\\d+)/g;var m;
  while((m=re.exec(best))){if(urns.indexOf(m[1])<0)urns.push(m[1]);}
  var btns=[];
  document.querySelectorAll('button').forEach(function(b){
    var a=b.getAttribute('aria-label')||'';
    if(/control menu/i.test(a))btns.push(b);
  });
  var posts=[];
  btns.forEach(function(btn,i){
    var el=btn,card=null;
    for(var d=0;d<12&&el;d++){
      el=el.parentElement;
      if(el&&el.querySelector('[data-testid=expandable-text-box]')){card=el;break;}
    }
    posts.push({urn:(i<urns.length)?urns[i]:'',
                txt:card?card.textContent.replace(/\\s+/g,' ').trim().slice(0,4000):''});
  });
  return JSON.stringify({urnCount:urns.length,posts:posts});
})()"""

# Google SERP: result links (/url?q= legacy wrapper, else direct http links).
GOOGLE_JS = """(function(){
  var links=[],seen={};
  document.querySelectorAll('a[href^="/url?"]').forEach(function(a){
    var m=(a.href||'').match(/[?&]q=([^&]+)/);
    if(!m)return;
    var u;try{u=decodeURIComponent(m[1]);}catch(e){return;}
    if(!u||seen[u])return;seen[u]=1;
    links.push({t:(a.textContent||'').trim().slice(0,140),u:u});
  });
  if(!links.length){
    document.querySelectorAll('a[href^="http"]').forEach(function(a){
      var h=a.getAttribute('href')||'';
      if(!h||seen[h])return;
      if(/google\\.|gstatic|googleusercontent|youtube\\.com\\/embed|policies\\./.test(h))return;
      seen[h]=1;
      links.push({t:(a.textContent||'').trim().slice(0,140),u:h});
    });
  }
  var body=document.body?document.body.innerText:'';
  return JSON.stringify({links:links.slice(0,25),
    nores:/no results|didn'?t match any|did not match/i.test(body),
    consent:/consent|cookie policy|before you continue/i.test(body)&&!links.length,
    title:document.title});
})()"""

DATE_RE = re.compile(r'^(?:[A-Z][a-z]{2} \d{4}|Present)\s*-\s*(?:[A-Z][a-z]{2} \d{4}|Present)?')
DUR_ONLY_RE = re.compile(r'^(?:Present|\d+\s*yrs?\s*(?:\d+\s*mos?)?|\d+\s*mos?)$')
TYPE_RE = re.compile(r'^(Full-time|Part-time|Contract|Freelance|Self-employed|Intern|Trainee)$')
POST_DATE_RE = re.compile(r'(Just now|\d+\s*(?:min|h|d|w|mo|yr)s?)\s*\u2022')
EMAIL_RE = re.compile(r'[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}')

# US + Europe location words for the post-filter
LOCATION_RE = re.compile(
    r'\b(united states|usa|u\.s\.|canada|united kingdom|\buk\b|ireland|france|germany|'
    r'netherlands|holland|spain|italy|sweden|denmark|norway|finland|poland|portugal|'
    r'belgium|switzerland|austria|luxembourg|czech|romania|greece|hungary|'
    r'new york|nyc|california|los angeles|san francisco|austin|chicago|boston|'
    r'miami|seattle|atlanta|texas|london|manchester|berlin|munich|paris|amsterdam|'
    r'milan|barcelona|madrid|stockholm|copenhagen|oslo|helsinki|dublin|zurich|'
    r'geneva|brussels|vienna|prague|warsaw|lisbon|athens|emea|europe)\b', re.I)

STOPWORDS = set("""the a an and or but of to in for on with at by from as is are was
were be been being am this that these those it its i we you they he she his her their
our your my me him them not no so if then than vs via more most other some such can
will would could should may might have has had do does did done about into over under
between during before after out up down off again further once here there when where
why how all any both each few own same too very just now linkedin https http www com
amp rt via year years month months week weeks day days ago post posts comment comments
people profile view see show full read""".split())


def sheet_urls(xlsx):
    """Profile-link column values of an existing leads workbook."""
    if not os.path.exists(xlsx):
        return set()
    from openpyxl import load_workbook
    ws = load_workbook(xlsx, read_only=True).active
    urls = set()
    for row in ws.iter_rows(min_row=2, min_col=2, max_col=2, values_only=True):
        if row[0]:
            urls.add(str(row[0]).strip().rstrip('/'))
    return urls


def days_ago(txt):
    txt = txt.strip().lower()
    if 'just now' in txt:
        return 0
    m = re.match(r'(\d+)\s*(min|h|d|w|mo|yr)', txt)
    if not m:
        return None
    n, unit = int(m.group(1)), m.group(2)
    return n * {'min': 0.001, 'h': 0.04, 'd': 1, 'w': 7, 'mo': 30.4, 'yr': 365}[unit]


def parse_post(txt):
    ptype = 'Post'
    m = re.match(r'(Feed post|Comment|Image|Document|Repost|Shared a post)', txt)
    if m:
        ptype = 'Comment' if m.group(1) == 'Comment' else 'Post'
    elif txt.startswith('Comment'):
        ptype = 'Comment'
    dm = POST_DATE_RE.search(txt)
    date_text, days = '', None
    if dm:
        date_text, days = dm.group(1), days_ago(dm.group(1))
    body = txt[dm.end():] if dm else txt
    body = re.sub(r'^\s*Edited\s*\u2022\s*', '', body)
    body = re.sub(r'[\d,\u200b\s]*\s*\d+\s*(?:reactions?|likes?)\s*$', '', body)
    body = re.sub(r'\s*\u2026\s*more\s*$', '', body)
    return {'type': ptype, 'date_text': date_text, 'days': days,
            'text': body.strip(), 'truncated': '\u2026 more' in txt}


def top_keywords(texts, n=12):
    """Most frequent meaningful words across posts/comments."""
    c = Counter()
    for t in texts:
        for w in re.findall(r"[A-Za-z][A-Za-z'-]{3,}", t.lower()):
            if w not in STOPWORDS:
                c[w] += 1
    return ', '.join(w for w, _ in c.most_common(n))


class D2CExplorer:
    def __init__(self, out_dir):
        self.out_dir = out_dir
        os.makedirs(out_dir, exist_ok=True)
        self.p_cand = os.path.join(out_dir, 'candidates.json')
        self.p_prof = os.path.join(out_dir, 'profiles.json')
        self.p_log = os.path.join(out_dir, 'progress.log')

    # ---------- chrome plumbing ----------
    def log(self, msg):
        line = time.strftime('%H:%M:%S ') + msg
        print(line, flush=True)
        with open(self.p_log, 'a') as f:
            f.write(line + '\n')

    def run_js(self, js, timeout=60):
        path = os.path.join(self.out_dir, '_cur.js')
        with open(path, 'w') as f:
            f.write(js)
        r = subprocess.run(['osascript', RUN_JS, path],
                           capture_output=True, text=True, timeout=timeout)
        if r.returncode != 0:
            raise RuntimeError('osascript: ' + r.stderr.strip()[:300])
        return r.stdout.strip()

    def nav(self, url):
        scpt = ('tell application "Google Chrome"\n'
                '    set URL of last tab of front window to "'
                + url.replace('"', '\\"') + '"\nend tell')
        path = os.path.join(self.out_dir, '_nav.scpt')
        with open(path, 'w') as f:
            f.write(scpt)
        r = subprocess.run(['osascript', path], capture_output=True,
                           text=True, timeout=30)
        if r.returncode != 0:
            raise RuntimeError('nav: ' + r.stderr.strip()[:200])

    def open_tab(self, url):
        """Open a NEW tab (front window) and return."""
        scpt = ('tell application "Google Chrome"\n'
                '    tell front window to make new tab with properties {URL:"'
                + url.replace('"', '\\"') + '"}\nend tell')
        path = os.path.join(self.out_dir, '_newtab.scpt')
        with open(path, 'w') as f:
            f.write(scpt)
        r = subprocess.run(['osascript', path], capture_output=True,
                           text=True, timeout=30)
        if r.returncode != 0:
            raise RuntimeError('newtab: ' + r.stderr.strip()[:200])

    def close_last_tab(self):
        scpt = ('tell application "Google Chrome"\n'
                '    close last tab of front window\nend tell')
        path = os.path.join(self.out_dir, '_closTab.scpt')
        with open(path, 'w') as f:
            f.write(scpt)
        subprocess.run(['osascript', path], capture_output=True,
                       text=True, timeout=30)

    @staticmethod
    def load(path):
        if os.path.exists(path):
            with open(path) as f:
                return json.load(f)
        return {} if 'profiles' in path else []

    @staticmethod
    def save(path, data):
        tmp = path + '.tmp'
        with open(tmp, 'w') as f:
            json.dump(data, f, indent=1)
        os.replace(tmp, path)

    # ---------- phases ----------
    def phase_search(self, keywords, pages_per_kw):
        cands = self.load(self.p_cand)
        if not isinstance(cands, list):
            cands = []
        have = {c['url'] for c in cands}
        for kw in keywords:
            for page in range(1, pages_per_kw + 1):
                # 1st-degree connections only
                url = ('https://www.linkedin.com/search/results/people/?keywords='
                       + quote(kw, safe='') + '&network=%5B%22F%22%5D&page='
                       + str(page))
                try:
                    self.nav(url)
                    time.sleep(random.uniform(10, 16))
                    self.run_js(SCROLL_MAIN_JS)   # human-like scroll on page
                    time.sleep(random.uniform(2, 4))
                    got = []
                    for attempt in range(3):
                        try:
                            got = json.loads(self.run_js(SEARCH_JS)).get('cards', [])
                        except Exception as e:
                            self.log('search %s p%d attempt %d js err: %s'
                                     % (kw, page, attempt, e))
                            time.sleep(4)
                            continue
                        if got:
                            break
                    new = [c for c in got if c['url'] not in have
                           and c.get('degree') == '1st']
                    for c in new:
                        have.add(c['url'])
                        cands.append(c)
                    self.save(self.p_cand, cands)
                    self.log('search "%s" page %d: %d cards (%d new 1st, %d total)'
                             % (kw, page, len(got), len(new), len(cands)))
                    if not got:
                        break
                except Exception as e:
                    self.log('search "%s" page %d ERROR %s' % (kw, page, str(e)[:120]))
                time.sleep(random.uniform(6, 12))
        return cands

    @staticmethod
    def matches(cand, inc_re, com_re, exc_re):
        text = cand.get('headline', '') + ' ' + cand.get('current', '')
        if not inc_re.search(text) or not com_re.search(text):
            return False
        if not LOCATION_RE.search(cand.get('location', '') or ''):
            return False
        cur = cand.get('current', '')
        if cur.lower().startswith('current:'):
            cur = cur.split(':', 1)[1].strip()
        company = cur.split(' at ')[-1].strip() if ' at ' in cur else ''
        if company and exc_re.search(company):
            return False
        return True

    def phase_profiles(self, cands, limit, delay_lo, delay_hi, break_every,
                       break_secs):
        profs = self.load(self.p_prof)
        done = 0
        for c in cands:
            if limit and done >= limit:
                break
            if c['url'] in profs:
                done += 1
                continue
            if break_every and done and done % break_every == 0:
                br = random.uniform(break_secs - 10, break_secs + 10)
                self.log('taking a %.0fs pause after %d profiles' % (br, done))
                time.sleep(br)
            rec = {'url': c['url'], 'name': c.get('name', ''),
                   'degree': c.get('degree', ''), 'headline': c.get('headline', ''),
                   'location': c.get('location', ''), 'currentLine': c.get('current', '')}
            try:
                self.nav(c['url'])
                time.sleep(random.uniform(8, 14))
                res = '{}'
                for attempt in range(3):
                    self.run_js(SCROLL_PATIENT_JS)
                    time.sleep(random.uniform(16, 22))
                    for _ in range(4):
                        res = self.run_js(EXP_JS)
                        if json.loads(res).get('ok'):
                            break
                        time.sleep(4)
                    if json.loads(res).get('ok'):
                        break
                try:
                    rec['expEvents'] = json.loads(res).get('events', [])
                except Exception:
                    rec['expEvents'] = []
                self.run_js(ABOUT_CLICK_JS)
                time.sleep(random.uniform(2, 3.5))
                try:
                    rec.update(json.loads(self.run_js(PROFILE_JS)))
                except Exception as e:
                    self.log('profile %s extract err: %s' % (c['url'], e))
                # recent activity
                self.nav(c['url'].rstrip('/') + '/recent-activity/all/')
                time.sleep(random.uniform(7, 12))
                self.run_js(SCROLL_MAIN_JS)
                time.sleep(random.uniform(3, 5))
                self.run_js(ACT_CLICK_JS)
                time.sleep(random.uniform(2, 3.5))
                try:
                    rec['activity'] = json.loads(self.run_js(ACT_JS))
                except Exception as e:
                    self.log('activity %s extract err: %s' % (c['url'], e))
                    rec['activity'] = {'urnCount': 0, 'posts': []}
            except Exception as e:
                rec['error'] = str(e)[:200]
                self.log('profile %s ERROR %s' % (c['url'], str(e)[:120]))
            profs[c['url']] = rec
            self.save(self.p_prof, profs)
            done += 1
            self.log('profile %d: %s | %s | exp=%d posts=%d'
                     % (done, rec.get('name', '')[:30],
                        rec.get('headline', '')[:40],
                        len(rec.get('expEvents', [])),
                        len(rec.get('activity', {}).get('posts', []))))
            time.sleep(random.uniform(delay_lo, delay_hi))
        self.save(self.p_prof, profs)
        self.log('phase profiles: %d records' % len(profs))
        return profs

    def phase_google(self, profs, delay_lo, delay_hi):
        """Per-profile public-link lookup via Google in a NEW tab."""
        for url, rec in list(profs.items()):
            if rec.get('googleDone'):
                continue
            name = rec.get('name', '') or ''
            co = ''
            tl = rec.get('topLines', [])
            for i, L in enumerate(tl):
                if L == 'Contact info' and i + 1 < len(tl):
                    co = tl[i + 1]
                    break
            q = '"%s"' % name
            if co:
                q += ' "%s"' % co
            q += ' -site:linkedin.com'
            gurl = ('https://www.google.com/search?q=' + quote(q, safe='')
                    + '&num=20&hl=en')
            try:
                self.open_tab(gurl)
                time.sleep(random.uniform(delay_lo, delay_hi))
                try:
                    g = json.loads(self.run_js(GOOGLE_JS))
                finally:
                    self.close_last_tab()   # close the Google tab
                rec['googleLinks'] = g.get('links', [])
                rec['googleNoResults'] = g.get('nores', False)
                rec['googleConsent'] = g.get('consent', False)
                rec['googleDone'] = True
                self.save(self.p_prof, profs)
                self.log('google %s: %d links%s'
                         % (name[:30], len(g.get('links', [])),
                            ' (no results)' if g.get('nores') else ''))
            except Exception as e:
                self.log('google %s ERROR %s' % (name[:30], str(e)[:120]))
                try:
                    self.close_last_tab()
                except Exception:
                    pass
            time.sleep(random.uniform(10, 20))

    # ---------- excel ----------
    def phase_xlsx(self, cands, profs, xlsx, max_posts):
        from openpyxl import Workbook, load_workbook
        from openpyxl.styles import Font, Alignment
        from openpyxl.utils import get_column_letter

        headers = ['Name', 'Profile Link', 'Current Role', 'Location',
                   'Profile Background', 'Current Company',
                   'Current Company URL', 'Email', 'Last %d Posts' % max_posts,
                   'Post Links', 'Top Keywords', 'Followers', 'Connections',
                   'Other Public Links']
        existing = set()
        if os.path.exists(xlsx):
            # append mode: keep existing rows, skip profiles already in the sheet
            wb = load_workbook(xlsx)
            ws = wb.active
            for row in ws.iter_rows(min_row=2, min_col=2, max_col=2,
                                    values_only=True):
                if row[0]:
                    existing.add(str(row[0]).strip().rstrip('/'))
            self.log('append mode: %d rows already in %s' % (len(existing), xlsx))
        else:
            wb = Workbook()
            ws = wb.active
            ws.title = 'D2C Leads'
            ws.append(headers)
            for c in ws[1]:
                c.font = Font(bold=True)
        link_font = Font(color='0563C1', underline='single')
        wrap = Alignment(wrap_text=True, vertical='top')

        def add_link(cell, url):
            if url:
                cell.hyperlink = url
                cell.value = url
                cell.font = link_font

        rows = 0
        for c in cands:
            p = profs.get(c['url'])
            if not p:
                continue
            if c['url'].rstrip('/') in existing:
                continue
            # current company + role from top card / experience
            cur_co, cur_url = '', ''
            tl = p.get('topLines', [])
            for i, L in enumerate(tl):
                if L == 'Contact info' and i + 1 < len(tl):
                    cur_co = tl[i + 1]
                    break
            if not cur_co:
                cl = p.get('currentLine', '')
                if cl.lower().startswith('current:'):
                    cl = cl.split(':', 1)[1].strip()
                cur_co = cl.split(' at ')[-1].strip() if ' at ' in cl else ''
            cur_url = (p.get('companyLinks') or [''])[0]
            if not cur_url:
                for ev in p.get('expEvents', []):
                    if ev.get('t') == 'li' and ev.get('href'):
                        cur_url = ev['href']
                        break
            followers = connections = ''
            for L in tl:
                m = re.match(r'^([\d,+]+)\s+followers?$', L, re.I)
                if m:
                    followers = m.group(1)
                m = re.match(r'^([\d,+]+\+?)\s+connections?$', L, re.I)
                if m:
                    connections = m.group(1)
            # posts (newest first, cap max_posts)
            act = p.get('activity', {}) or {}
            zip_ok = act.get('urnCount') == len(act.get('posts', []))
            post_texts, post_links, act_texts = [], [], []
            for i, item in enumerate(act.get('posts', [])[:max_posts]):
                pp = parse_post(item.get('txt', ''))
                act_texts.append(pp['text'])
                post_texts.append('[%s ago] %s%s'
                                  % (pp['date_text'], pp['text'],
                                     ' (\u2026truncated)' if pp['truncated'] else ''))
                post_links.append(
                    ('https://www.linkedin.com/feed/update/urn:li:activity:%s'
                     % item['urn']) if zip_ok and item.get('urn')
                    else c['url'].rstrip('/') + '/recent-activity/all/')
            # keywords over all rendered activity text
            kw_src = [parse_post(i.get('txt', ''))['text']
                      for i in act.get('posts', [])]
            keywords = top_keywords(kw_src or act_texts)
            # email: mailto link or visible email in about/experience
            email = ''
            if p.get('mailtos'):
                email = p['mailtos'][0]
            else:
                corpus = (p.get('about', '') + ' ' + ' '.join(
                    e.get('text', '') for e in p.get('expEvents', [])
                    if e.get('t') == 'p'))
                m = EMAIL_RE.search(corpus)
                if m:
                    email = m.group(0)
            # google public links
            glinks = []
            for L in p.get('googleLinks', []):
                u = L.get('u', '')
                if u and u not in glinks:
                    glinks.append(u)
            ws.append([p.get('name', ''), '', '', c.get('location', ''),
                       p.get('about', ''), cur_co, '', email,
                       '\n'.join(post_texts), '', keywords, followers,
                       connections, ''])
            r = ws.max_row
            # current role: prefer headline-derived title line, else search card
            role = ''
            if tl:
                role = tl[1] if len(tl) > 1 else ''
            ws.cell(row=r, column=3).value = role or c.get('headline', '')
            add_link(ws.cell(row=r, column=2), c['url'])
            if cur_url:
                add_link(ws.cell(row=r, column=7), cur_url)
            lc = ws.cell(row=r, column=10)
            lc.value = '\n'.join(post_links)
            gc = ws.cell(row=r, column=14)
            gc.value = '\n'.join(glinks[:15])
            for col in (5, 9, 10, 11, 14):
                ws.cell(row=r, column=col).alignment = wrap
            rows += 1

        for i, w in enumerate([24, 42, 34, 24, 55, 26, 42, 30, 60, 45, 30,
                               12, 12, 45], 1):
            ws.column_dimensions[get_column_letter(i)].width = w
        ws.freeze_panes = 'A2'
        wb.save(xlsx)
        self.log('phase xlsx: saved %s (%d rows)' % (xlsx, rows))


def main():
    ap = argparse.ArgumentParser(description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('--keywords', default='e-commerce,DTC,D2C,"direct to consumer",ecommerce',
                    help='comma-separated people-search keywords')
    ap.add_argument('--pages-per-keyword', type=int, default=4)
    ap.add_argument('--include-re', default=r'\b(vp|svp|evp|avp|chief|c[tod]?o|ceo|coo|cmo|cdo|president|head|director|general manager|gm|owner|founder|co-?founder|partner|leader|lead|manager)\b',
                    help='seniority regex')
    ap.add_argument('--commerce-re', default=r'(e-?commerce|ecomm|commerce|digital|omni|retail|dtc|d2c|direct.to.consumer|brand|category|cpg|fmcg|shop|store|consumer)',
                    help='domain regex')
    ap.add_argument('--exclude-re', default=r'\b(amazon|walmart|target|etsy|ebay|flipkart|myntra|snapdeal|alibaba|aliexpress|shopee|lazada|meesho|agency|agencies|consulting|consultancy|marketplace|recruiting|staffing|jobs|careers)\b',
                    help='companies to exclude (current employer) — marketplaces + agencies/vendor firms')
    ap.add_argument('--limit', type=int, default=0, help='max profiles (0=all)')
    ap.add_argument('--max-posts', type=int, default=10, help='posts per person (default 10)')
    ap.add_argument('--delay-lo', type=float, default=20, help='min s between profiles')
    ap.add_argument('--delay-hi', type=float, default=40, help='max s between profiles')
    ap.add_argument('--break-every', type=int, default=20,
                    help='pause every N profiles (default 20)')
    ap.add_argument('--break-secs', type=float, default=300,
                    help='pause length in seconds (default 300 = 5 min)')
    ap.add_argument('--out-dir', default='/tmp/li_d2c')
    ap.add_argument('--xlsx', default=None)
    ap.add_argument('--xlsx-only', action='store_true')
    ap.add_argument('--discover-only', action='store_true')
    ap.add_argument('--skip-google', action='store_true',
                    help='skip the Google public-link lookups')
    a = ap.parse_args()

    xlsx = a.xlsx or os.path.join(a.out_dir, 'linkedin_d2c_leads.xlsx')
    s = D2CExplorer(a.out_dir)
    kws = [k.strip() for k in a.keywords.split(',') if k.strip()]

    if a.xlsx_only:
        s.phase_xlsx(s.load(s.p_cand), s.load(s.p_prof), xlsx, a.max_posts)
        return

    cands = s.phase_search(kws, a.pages_per_keyword)
    inc = re.compile(a.include_re, re.I)
    com = re.compile(a.commerce_re, re.I)
    exc = re.compile(a.exclude_re, re.I)
    before = len(cands)
    kept = [c for c in cands if D2CExplorer.matches(c, inc, com, exc)
            and c.get('degree') == '1st']
    s.save(s.p_cand, kept)
    s.log('filter: %d -> %d candidates (1st degree, D2C, US/EU)' % (before, len(kept)))
    # redundancy: never re-scrape profiles already in the target workbook
    already = sheet_urls(xlsx)
    if already:
        n0 = len(kept)
        kept = [c for c in kept if c['url'].rstrip('/') not in already]
        s.log('redundancy: %d already in %s — skipping (%d new)'
              % (n0 - len(kept), xlsx, len(kept)))
    s.save(s.p_cand, kept)
    cands = kept

    if a.discover_only:
        for c in cands[:20]:
            s.log('  %s | %s | %s' % (c.get('name', '')[:25],
                                      c.get('degree', ''),
                                      c.get('headline', '')[:60]))
        return

    s.phase_profiles(cands, a.limit, a.delay_lo, a.delay_hi,
                     a.break_every, a.break_secs)
    profs = s.load(s.p_prof)
    if not a.skip_google:
        s.phase_google(profs, 15, 30)
        profs = s.load(s.p_prof)
    s.phase_xlsx(cands, profs, xlsx, a.max_posts)
    s.log('ALL DONE')


if __name__ == '__main__':
    main()