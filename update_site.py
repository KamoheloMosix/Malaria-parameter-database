#!/usr/bin/env python3
"""
One-command update for the Malaria Parameter Database website.

HOW TO USE
  1. Download your reviewed workbook as .xlsx (File > Download > Microsoft Excel) and
     drop it in this folder (any file name ending in .xlsx; the newest one is used).
  2. Run:        python update_site.py
     (or double-click update.bat on Windows / update.command on Mac)
  3. Upload the new data.js and data.csv to GitHub (or run:  python update_site.py --push )

Options:
  python update_site.py "path/to/workbook.xlsx"   use a specific file
  python update_site.py --push                    also git add / commit / push data.js + data.csv

Needs:  Python 3  and  openpyxl   (pip install openpyxl)
"""
import sys, os, re, csv, json, glob, subprocess, collections, datetime

HERE = os.path.dirname(os.path.abspath(__file__))
args = [a for a in sys.argv[1:] if not a.startswith('--')]
PUSH = '--push' in sys.argv

try:
    import openpyxl
except ImportError:
    sys.exit("openpyxl is missing. Run:  pip install openpyxl   then try again.")

# ---- 1. find the workbook -------------------------------------------------
if args:
    src = args[0]
else:
    found = [f for f in glob.glob(os.path.join(HERE, '*.xlsx')) if not os.path.basename(f).startswith('~$')]
    if not found:
        sys.exit("No .xlsx file found in this folder.\nDrop your downloaded workbook next to update_site.py and run again.")
    src = max(found, key=os.path.getmtime)
if not os.path.exists(src):
    sys.exit("File not found: " + src)
print("Reading:", os.path.basename(src), "(modified %s)" % datetime.datetime.fromtimestamp(os.path.getmtime(src)).strftime('%Y-%m-%d %H:%M'))

wb = openpyxl.load_workbook(src, data_only=True)
sheet = 'Parameters' if 'Parameters' in wb.sheetnames else wb.sheetnames[0]
ws = wb[sheet]
print("Sheet:", sheet)

# ---- 2. map columns by header name (so column order doesn't matter) --------
COLS = {'ID':'id','Category':'category','Sub-category':'sub','Standardised parameter (concept)':'concept',
 'Parameter type':'ptype','Parameter Name':'name','Description':'desc','Point estimate':'est','Lower bound':'lo',
 'Upper bound':'hi','Units':'units','Country':'country','Region / setting':'region','Year':'year',
 'Source Url':'url','Source Reference':'ref','Notes':'notes','Contributor':'contributor','Review status':'status'}
hdr = [str(c.value).strip() if c.value is not None else '' for c in ws[1]]
low = {h.lower(): i for i, h in enumerate(hdr)}
idx = {}
missing = []
for h, k in COLS.items():
    i = low.get(h.lower())
    if i is None: missing.append(h)
    else: idx[k] = i
if missing:
    sys.exit("These columns were not found in row 1 of the sheet: %s\nHeaders found: %s\n"
             "Did someone rename a column? Rename it back, or tell Claude." % (missing, hdr))

def clean(v):
    if v is None: return ''
    if isinstance(v, float) and v.is_integer(): return str(int(v))
    if isinstance(v, float): return repr(v) if abs(v) < 1e-4 or abs(v) >= 1e7 else str(round(v, 10)).rstrip('0').rstrip('.')
    s = str(v).strip()
    return '' if s in ('-', 'None', 'nan') else s

rows = []
for r in ws.iter_rows(min_row=2, values_only=True):
    if not r or not r[idx['id']]: continue
    rows.append({k: clean(r[i]) if i < len(r) else '' for k, i in idx.items()})
if not rows:
    sys.exit("No data rows found (is column A / ID empty?).")

# ---- 3. sanity checks ------------------------------------------------------
ids = [d['id'] for d in rows]
dups = [i for i, n in collections.Counter(ids).items() if n > 1]
errs = [d['id'] for d in rows if any(v.startswith('#') and v.endswith(('!', '?', 'A')) for v in d.values())]
cnt = collections.Counter(d['concept'] for d in rows)
for d in rows: d['group'] = cnt[d['concept']]

print("\n%d records" % len(rows))
for s, n in collections.Counter(d['status'] or '(blank)' for d in rows).most_common(): print("   %-22s %d" % (s, n))
warn = []
if dups: warn.append("Duplicate IDs: %s" % dups)
if errs: warn.append("Cells showing a spreadsheet error (#ERROR!, #REF!...) in: %s  <- fix these in the sheet" % errs)
blank_concept = [d['id'] for d in rows if not d['concept']]
if blank_concept: warn.append("Rows with no Standardised parameter (concept): %s" % blank_concept[:15])

# text cells that are really formulas (a note starting with "=" turns into #ERROR!/blank)
raw = openpyxl.load_workbook(src)[sheet]
for k in ('notes', 'desc', 'name', 'ref'):
    bad = [str(raw.cell(row=r, column=idx[k] + 1).value)[:25] and str(raw.cell(row=r, column=idx['id'] + 1).value)
           for r in range(2, raw.max_row + 1)
           if str(raw.cell(row=r, column=idx[k] + 1).value or '').startswith('=')]
    if bad: warn.append("%d '%s' cell(s) start with '=' so the spreadsheet treats them as formulas and they come out blank: %s\n      Fix: start the text with a word, e.g. 'Equals 1/50 per day'." % (len(bad), k, bad[:12]))

# new concepts that have no search aliases yet
ap = os.path.join(HERE, 'aliases.js')
if os.path.exists(ap):
    txt = open(ap, encoding='utf-8').read()
    m = re.search(r'window\.MPD_ALIASES\s*=\s*(\{.*\})\s*;?\s*$', txt, re.S)
    try:
        known = set(json.loads(m.group(1))['concepts'].keys())
        new = sorted(c for c in cnt if c and c not in known)
        if new: warn.append("%d concept(s) have no search aliases yet (they still work, but are harder to find):\n      - %s\n      Ask Claude to add aliases, or add them to aliases.js." % (len(new), "\n      - ".join(new)))
    except Exception:
        pass
if warn:
    print("\nWARNINGS")
    for w in warn: print("  !", w)

# ---- 4. write the two files the website uses -------------------------------
with open(os.path.join(HERE, 'data.js'), 'w', encoding='utf-8') as f:
    f.write('window.MPD_DATA=' + json.dumps(rows, ensure_ascii=False) + ';\n')
keys = ['id','category','sub','concept','ptype','name','desc','est','lo','hi','units','country','region','year','url','ref','notes','contributor','status']
nice = ['ID','Category','Sub-category','Standardised parameter','Parameter type','Parameter name','Description','Point estimate','Lower bound','Upper bound','Units','Country','Region / setting','Year','Source URL','Source reference','Notes','Contributor','Review status']
with open(os.path.join(HERE, 'data.csv'), 'w', newline='', encoding='utf-8-sig') as f:
    w = csv.writer(f); w.writerow(nice)
    for d in rows: w.writerow([d[k] for k in keys])
print("\nDone. Updated data.js and data.csv in", HERE)

# ---- 5. optional: push to GitHub ------------------------------------------
if PUSH:
    def git(*a):
        return subprocess.run(['git', '-C', HERE] + list(a), capture_output=True, text=True)
    if git('rev-parse', '--is-inside-work-tree').returncode != 0:
        sys.exit("--push needs this folder to be a git repository (cloned from GitHub). Upload the 2 files by hand instead.")
    git('add', 'data.js', 'data.csv')
    c = git('commit', '-m', 'Update data (%d records, %s)' % (len(rows), datetime.date.today()))
    if 'nothing to commit' in (c.stdout + c.stderr):
        print("Nothing changed since the last upload.")
    else:
        p = git('push')
        print(p.stdout + p.stderr if p.returncode else "Pushed to GitHub. The site updates in 1-2 minutes.")
else:
    print("Next: upload data.js and data.csv to GitHub (or rerun with --push).")
