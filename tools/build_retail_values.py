#!/usr/bin/env python3
"""Rebuild retail.json (the POS's in-store prices and suggested Swappa prices) straight from MASTER BUYBACK SHEET 2.0,
using Google Sheets get_values results instead of an .xlsx export (Dec 10 2026: runs every day after the morning sheet refresh).

Usage:  python3 tools/build_retail_values.py <dir | session> [previous retail.json] > retail.json
  dir     : a folder with one JSON file per range, each the get_values result {"range": ..., "values": [...]}
  session : first call get_values (spreadsheet 1D3SAeT3T6-zP51u7kSy005HMo7z0NCMJ5kbfg-3I7hY) for the ranges in RANGES below,
            then this script finds the results in this machine's Claude session files (~/.claude/projects/**) itself.

Same output as tools/build_retail.py: {"asof": "MASTER BUYBACK SHEET 2.0 · <sheet date YYYY-MM-DD>", "rows": [...]},
row = [family, model key, variant key, storage key, retail, sheet model, sheet variant, sheet storage, Swappa list].
"asof" is the sheet's own LAST UPDATED date (A1 of the iPhone tab), so the POS shows how old the prices really are.
Exit code 2 (and nothing on stdout) when a range is missing or the row counts look wrong.
"""
import json, re, sys, os, glob
from datetime import date, datetime

# tab -> (range to pull, header row (1-based), RETAIL col, family, Swappa col)   (0-based columns, same as build_retail.py)
RANGES = {
    'IPHONES (UNLK / PAID OFF)': ("'IPHONES (UNLK / PAID OFF)'!A1:P700", 4, 15, 'phone', 14),
    'SAMSUNG': ('SAMSUNG!A1:O700', 5, 14, 'phone', 13),
    'PIXEL': ('PIXEL!A1:O400', 5, 14, 'phone', 13),
    'IPADS': ('IPADS!A1:N500', 4, 13, 'ipad', 11),
    'APPLE WATCH': ("'APPLE WATCH'!A1:N300", 5, 13, 'watch', 11),
    'SURFACE PRO': ("'SURFACE PRO'!A1:N300", 5, 13, 'other', 11),
    'GAME CONSOLE': ("'GAME CONSOLE'!A1:N300", 5, 13, 'other', 11),
    'MACBOOK': ('MACBOOK!A1:N400', 5, 13, 'mac', 11),
}

def tab_of(rng):
    t = str(rng).split('!')[0].strip("'")
    return t if t in RANGES else None

def load(src):
    found = {}
    def take(d, stamp):
        if not (isinstance(d, dict) and isinstance(d.get('values'), list)): return
        t = tab_of(d.get('range', ''))
        if t and (t not in found or stamp >= found[t][0]): found[t] = (stamp, d['values'])
    if src != 'session':
        for fp in glob.glob(os.path.join(src, '*.json')):
            try: take(json.load(open(fp)), os.path.getmtime(fp))
            except Exception: pass
        return {k: v[1] for k, v in found.items()}
    files = glob.glob(os.path.expanduser('~/.claude/projects/**/*.jsonl'), recursive=True)
    files += glob.glob(os.path.expanduser('~/.claude/projects/**/tool-results/*'), recursive=True)
    files.sort(key=os.path.getmtime)
    dec = json.JSONDecoder()
    def scan(text, stamp):
        i = 0
        while True:
            mm = re.compile(r'\{\s*"range"').search(text, i)
            if not mm: return
            i = mm.start()
            try:
                o, j = dec.raw_decode(text, i); take(o, stamp); i = j
            except Exception: i += 8
    def walk(o, stamp):
        if isinstance(o, str):
            if '"range"' in o: scan(o, stamp)
        elif isinstance(o, dict):
            take(o, stamp)
            for v in o.values(): walk(v, stamp)
        elif isinstance(o, list):
            for v in o: walk(v, stamp)
    for fp in files:
        if not os.path.isfile(fp): continue
        mt = os.path.getmtime(fp)
        txt = open(fp, errors='ignore').read()
        if fp.endswith('.jsonl'):
            for n, line in enumerate(txt.splitlines()):
                if '"range' not in line and 'range\\"' not in line: continue
                try: walk(json.loads(line), mt + n * 1e-7)
                except Exception: pass
        else:
            scan(txt, mt)
            try: walk(json.loads(txt), mt)
            except Exception: pass
    return {k: v[1] for k, v in found.items()}

def nm(s):
    s = s.lower().replace('+', ' plus ')
    s = re.sub(r'\b(apple|google|samsung|motorola)\b', '', s)
    s = re.sub(r'(\d)\.(\d)', r'\1\2', s)
    s = re.sub(r'[^a-z0-9 ]', ' ', s); return re.sub(r'\s+', ' ', s).strip()
def sto(s):
    m = re.match(r'(\d+)(GB|TB|MM)', str(s or '').upper().replace(' ', '')); return (m.group(1) + m.group(2).lower()) if m else ''
def num(v):
    if isinstance(v, (int, float)): return float(v) if v > 0 else None
    t = str(v or '').strip().replace('$', '').replace(',', '')
    return float(t) if re.fullmatch(r'\d+(\.\d+)?', t) and float(t) > 0 else None
cell = lambda r, i: r[i] if i < len(r) else ''

D = load(sys.argv[1] if len(sys.argv) > 1 else 'session')
missing = [t for t in RANGES if t not in D]
if missing:
    print('MISSING ranges:', missing, file=sys.stderr); sys.exit(2)

rows, counts = [], {}
for name, (_, hdr, col, fam, sw) in RANGES.items():
    vals, n0 = D[name], len(rows)
    if fam == 'mac':
        cur = None
        for r in vals[hdr:]:
            m = str(cell(r, 0) or '').strip()
            if not m or m == 'MODEL': continue
            if m.startswith('UPGRADE'):
                b = re.match(r'\+\$(\d+)', str(cell(r, 13) or '')); ram = re.search(r'(\d+)GB', m)
                if cur and b and ram and int(b.group(1)) > 0: rows.append(['macup', cur, ram.group(1) + 'gb', '', int(b.group(1)), '', '', ''])
            elif num(cell(r, 13)):
                cur = nm(m); rows.append(['mac', cur, nm(str(cell(r, 1) or '')), sto(cell(r, 2)), num(cell(r, 13)), m, str(cell(r, 1) or '').strip(), str(cell(r, 2) or '').strip(), num(cell(r, 11))])
    else:
        cur = None
        for r in vals[hdr:]:
            if str(cell(r, 0) or '').strip(): cur = str(cell(r, 0)).strip()
            rt = num(cell(r, col))
            if not cur or not rt: continue
            c = str(cell(r, 1) or '').strip(); cl = c.lower()
            kv = ('U' if cl.startswith('unl') else 'A' if cl == 'att' else 'O') if fam == 'phone' else ('W' if cl == 'wifi' else 'C' if cl == 'cellular' else 'WC') if fam == 'ipad' else nm(c)
            rows.append([fam, nm(cur), kv, sto(cell(r, 2)), rt, cur, c, str(cell(r, 2) or '').strip(), num(cell(r, sw))])
    counts[name] = len(rows) - n0

# RAM-upgrade rows the sheet can't give right now (e.g. its iMac 24 M3 16GB row shows #ERROR!): keep the ones from the previous file
if len(sys.argv) > 2 and os.path.exists(sys.argv[2]):
    have = {(r[1], r[2]) for r in rows if r[0] == 'macup'}
    for r in json.load(open(sys.argv[2])).get('rows', []):
        if r[0] == 'macup' and (r[1], r[2]) not in have:
            rows.append(r); print('kept from previous file:', r[:5], file=sys.stderr)

# the sheet's own date ("LAST UPDATED: Wed Dec 10, 2026 ...") so the POS knows how fresh the prices are
a1 = ' '.join(str(x) for x in (D['IPHONES (UNLK / PAID OFF)'][0] if D['IPHONES (UNLK / PAID OFF)'] else []))
m = re.search(r'([A-Z][a-z]{2})\w*\s+(\d{1,2}),\s*(\d{4})', a1)
asof = datetime.strptime(f'{m.group(1)} {m.group(2)} {m.group(3)}', '%b %d %Y').date().isoformat() if m else date.today().isoformat()

low = {'IPHONES (UNLK / PAID OFF)': 300, 'SAMSUNG': 150, 'PIXEL': 50, 'IPADS': 100, 'MACBOOK': 50}
bad = {k: counts.get(k, 0) for k, n in low.items() if counts.get(k, 0) < n}
withsw = sum(1 for r in rows if len(r) > 8 and r[8])
print(json.dumps({'counts': counts, 'rows': len(rows), 'withSwappa': withsw, 'asof': asof, 'sheetA1': a1[:80]}), file=sys.stderr)
if bad or withsw < 300:
    print('LOW COUNTS:', bad, 'with Swappa price:', withsw, file=sys.stderr); sys.exit(2)
print(json.dumps({'asof': 'MASTER BUYBACK SHEET 2.0 · ' + asof, 'rows': rows}, separators=(',', ':')))
