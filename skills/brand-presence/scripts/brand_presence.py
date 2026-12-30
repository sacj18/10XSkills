#!/usr/bin/env python3
"""Brand presence & distribution-channel checker.

Takes a list of brand names (from a previous run's Excel, a txt file, or the
command line) and, for each brand, runs slow human-paced Google searches to
see where the brand is sold: amazon, ebay, target, walmart, etsy, plus a
general Google presence check. Writes one Excel row per brand.

Drives an already-running Chrome window (last tab of the front window) via
AppleScript. Pacing: 12-25 s per query, 3-5 min pause every 10 queries.
Do not shorten — Google is the most block-prone target here.

Usage:
  # from a previous run's Excel (brand names in a column)
  python3 brand_presence.py --brands-xlsx ~/Desktop/LinkedIn_D2C_Leads.xlsx \
      --column "Current Company" --out-dir /tmp/li_brands

  # from a txt file (one brand per line) or inline
  python3 brand_presence.py --brands-file brands.txt --out-dir /tmp/li_brands
  python3 brand_presence.py --brands "Glossier,Ruggable" --out-dir /tmp/li_brands

  # rebuild Excel only from saved state
  python3 brand_presence.py --out-dir /tmp/li_brands --xlsx-only

State files (resumable): {out-dir}/brands.json, progress.log
"""
import argparse, json, os, random, re, subprocess, time
from urllib.parse import quote

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
RUN_JS = os.path.join(SCRIPT_DIR, "run_js.scpt")

# channel -> Google site: domain to probe (None = general presence only)
CHANNELS = [
    ('General', None),
    ('Amazon', 'amazon.com'),
    ('eBay', 'ebay.com'),
    ('Target', 'target.com'),
    ('Walmart', 'walmart.com'),
    ('Etsy', 'etsy.com'),
]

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
  var m=body.match(/About\\s+([\\d,]+)\\s+results?/i)||body.match(/([\\d,]+)\\s+results?/i);
  return JSON.stringify({links:links.slice(0,25),
    results:m?m[1]:'',
    nores:/no results|didn'?t match any|did not match/i.test(body),
    consent:/consent|cookie policy|before you continue/i.test(body)&&!links.length,
    title:document.title});
})()"""


def domain_of(url):
    m = re.match(r'https?://(?:www\d?\.|www\.)?([^/?]+)', url or '')
    return m.group(1).lower() if m else ''


class BrandChecker:
    def __init__(self, out_dir):
        self.out_dir = out_dir
        os.makedirs(out_dir, exist_ok=True)
        self.p_data = os.path.join(out_dir, 'brands.json')
        self.p_log = os.path.join(out_dir, 'progress.log')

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

    def load(self):
        if os.path.exists(self.p_data):
            with open(self.p_data) as f:
                return json.load(f)
        return {}

    def save(self, data):
        tmp = self.p_data + '.tmp'
        with open(tmp, 'w') as f:
            json.dump(data, f, indent=1)
        os.replace(tmp, self.p_data)

    def search(self, query):
        """Navigate to a Google SERP and extract results. Raises on failure."""
        url = ('https://www.google.com/search?q=' + quote(query, safe='')
               + '&num=20&hl=en')
        self.nav(url)
        time.sleep(random.uniform(12, 25))
        return json.loads(self.run_js(GOOGLE_JS))

    def run(self, brands, delay_lo, delay_hi, break_every, break_secs):
        data = self.load()
        qcount = 0
        for brand in brands:
            key = brand.lower().strip()
            rec = data.get(key, {'brand': brand, 'channels': {}})
            data[key] = rec
            for cname, domain in CHANNELS:
                ck = rec['channels'].get(cname)
                if ck and ck.get('done'):
                    continue
                if break_every and qcount and qcount % break_every == 0:
                    br = random.uniform(break_secs - 30, break_secs + 30)
                    self.log('pausing %.0fs after %d queries' % (br, qcount))
                    time.sleep(br)
                q = '"%s"' % brand
                if domain:
                    q = 'site:%s "%s"' % (domain, brand)
                try:
                    g = self.search(q)
                    rec['channels'][cname] = {
                        'done': True,
                        'present': bool(g.get('links')) and not g.get('nores'),
                        'results': g.get('results', ''),
                        'consent': g.get('consent', False),
                        'top': [{'title': L.get('t', ''), 'url': L.get('u', '')}
                                for L in g.get('links', [])[:5]],
                    }
                    self.log('%s / %s: %s%s' % (brand, cname,
                             'present' if rec['channels'][cname]['present']
                             else 'none',
                             ' (consent wall)' if g.get('consent') else ''))
                except Exception as e:
                    rec['channels'][cname] = {'done': False,
                                              'error': str(e)[:200]}
                    self.log('%s / %s ERROR %s' % (brand, cname, str(e)[:120]))
                qcount += 1
                self.save(data)
                time.sleep(random.uniform(delay_lo, delay_hi))
        self.save(data)
        self.log('phase search: %d brands, %d queries' % (len(data), qcount))
        return data

    def xlsx(self, data, xlsx):
        from openpyxl import Workbook
        from openpyxl.styles import Font, Alignment
        from openpyxl.utils import get_column_letter

        wb = Workbook()
        ws = wb.active
        ws.title = 'Brand Presence'
        headers = ['Brand'] + [c[0] for c in CHANNELS] + \
            ['Distribution Channels Found', 'Top Result Links', 'Notes']
        ws.append(headers)
        for c in ws[1]:
            c.font = Font(bold=True)
        link_font = Font(color='0563C1', underline='single')
        wrap = Alignment(wrap_text=True, vertical='top')

        for rec in data.values():
            chans, links, notes = [], [], []
            for cname, _ in CHANNELS:
                ck = rec['channels'].get(cname)
                if not ck:
                    continue
                if ck.get('error'):
                    notes.append('%s: error (%s)' % (cname, ck['error'][:60]))
                elif ck.get('consent'):
                    notes.append('%s: consent wall, check manually' % cname)
                elif cname == 'General':
                    if ck.get('present'):
                        notes.append('Google: %s results' % (ck.get('results') or '?'))
                elif ck.get('present'):
                    chans.append(cname)
                    for t in ck.get('top', [])[:3]:
                        if t['url']:
                            links.append('%s: %s' % (cname, t['url']))
            row = [rec['brand']]
            for cname, _ in CHANNELS:
                ck = rec['channels'].get(cname)
                if not ck:
                    row.append('')
                elif ck.get('error'):
                    row.append('ERROR')
                elif ck.get('consent'):
                    row.append('consent wall')
                elif cname == 'General':
                    row.append('yes (%s results)' % (ck.get('results') or '?')
                               if ck.get('present') else 'no')
                else:
                    row.append('yes' if ck.get('present') else 'no')
            row += [', '.join(chans) or 'none found', '', '; '.join(notes)]
            ws.append(row)
            r = ws.max_row
            lc = ws.cell(row=r, column=len(headers) - 1)
            lc.value = '\n'.join(links)
            lc.alignment = wrap
            ws.cell(row=r, column=len(headers)).alignment = wrap
        for i, w in enumerate([26, 22, 10, 10, 10, 10, 10, 30, 55, 45], 1):
            ws.column_dimensions[get_column_letter(i)].width = w
        ws.freeze_panes = 'A2'
        wb.save(xlsx)
        self.log('saved %s (%d rows)' % (xlsx, len(data)))


def main():
    ap = argparse.ArgumentParser(description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('--brands-xlsx', help='Excel from a previous run')
    ap.add_argument('--sheet', default=None, help='sheet name (default: active)')
    ap.add_argument('--column', default='Current Company',
                    help='column header containing brand names')
    ap.add_argument('--brands-file', help='txt file, one brand per line')
    ap.add_argument('--brands', help='comma-separated brand names')
    ap.add_argument('--delay-lo', type=float, default=12)
    ap.add_argument('--delay-hi', type=float, default=25)
    ap.add_argument('--break-every', type=int, default=10,
                    help='pause every N queries (0=off)')
    ap.add_argument('--break-secs', type=float, default=240)
    ap.add_argument('--out-dir', default='/tmp/li_brands')
    ap.add_argument('--xlsx', default=None)
    ap.add_argument('--xlsx-only', action='store_true')
    a = ap.parse_args()

    xlsx = a.xlsx or os.path.join(a.out_dir, 'Brand_Presence.xlsx')
    s = BrandChecker(a.out_dir)

    if a.xlsx_only:
        s.xlsx(s.load(), xlsx)
        return

    brands = []
    if a.brands_xlsx:
        from openpyxl import load_workbook
        wb = load_workbook(a.brands_xlsx, read_only=True)
        ws = wb[a.sheet] if a.sheet else wb.active
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            raise SystemExit('empty sheet')
        hdr = [str(h or '') for h in rows[0]]
        if a.column in hdr:
            idx = hdr.index(a.column)
            brands = [str(r[idx]).strip() for r in rows[1:]
                      if idx < len(r) and r[idx]]
        else:
            # fall back: first non-empty column
            brands = [str(r[0]).strip() for r in rows[1:] if r and r[0]]
    if a.brands_file:
        with open(a.brands_file) as f:
            brands += [l.strip() for l in f if l.strip()]
    if a.brands:
        brands += [b.strip() for b in a.brands.split(',') if b.strip()]
    if not brands:
        raise SystemExit('no brands: pass --brands-xlsx / --brands-file / --brands')
    # dedupe, keep order
    seen, uniq = set(), []
    for b in brands:
        if b.lower() not in seen:
            seen.add(b.lower())
            uniq.append(b)
    s.log('%d brands to check' % len(uniq))
    data = s.run(uniq, a.delay_lo, a.delay_hi, a.break_every, a.break_secs)
    s.xlsx(data, xlsx)
    s.log('ALL DONE')


if __name__ == '__main__':
    main()