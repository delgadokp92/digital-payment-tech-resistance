"""
Generate a RIS file of all YES papers with author keywords, for VOSviewer.
Merges keywords from all 4 raw sources (Scopus, IEEE, EBSCO, ScienceDirect).
Output: results/vosviewer_all.ris
→ Load in VOSviewer: Create map → bibliographic data → RIS tab
"""
import sys, re, pandas as pd
from pathlib import Path

sys.stdout.reconfigure(encoding='utf-8')

BASE = Path(r"D:\Research & Publications\review_DigPay-techResistance")
XLSX = BASE / 'corpus' / 'eligibility_review.xlsx'
RAW  = BASE / 'corpus' / 'raw'
OUT  = BASE / 'results' / 'vosviewer_all.ris'

# ── NAICS/noise filter (same as script 20) ────────────────────────────────────
_NOISE = re.compile(
    r'^(all other|electronic shopping|rv \(|recreational|bed-and-breakfast|'
    r'convention and visitor|casino hotel|hotel|financial transaction|'
    r'naics|sic |accommodation|campground|amusement|informa uk)', re.I)

def norm_title(t):
    t = str(t or '').lower().strip()
    t = re.sub(r'[^\w\s]', ' ', t)
    return re.sub(r'\s+', ' ', t).strip()

def split_kw(raw, sep=';'):
    if not raw or (isinstance(raw, float)):
        return []
    parts = re.split(r'[;,]' if sep == 'any' else sep, str(raw))
    return [k.strip().lower() for k in parts
            if k.strip() and len(k.strip()) > 1 and not _NOISE.match(k.strip())]

def parse_bibtex(text):
    for entry in re.split(r'(?=@\w+\{)', text):
        if not entry.strip().startswith('@'):
            continue
        tm = re.search(r'(?<![a-z])title\s*=\s*\{(.+?)\}', entry, re.S | re.I)
        km = re.search(r'(?<![a-z])keywords\s*=\s*\{(.+?)\}', entry, re.S | re.I)
        am = re.search(r'(?<![a-z])author\s*=\s*\{(.+?)\}', entry, re.S | re.I)
        ym = re.search(r'(?<![a-z])year\s*=\s*\{?(\d{4})\}?', entry, re.S | re.I)
        if tm:
            yield {
                'title':    tm.group(1).strip(),
                'keywords': km.group(1).strip() if km else '',
                'authors':  am.group(1).strip() if am else '',
                'year':     ym.group(1).strip() if ym else '',
            }

# ── Load YES papers ───────────────────────────────────────────────────────────
df_el = pd.read_excel(XLSX, sheet_name='Eligibility')
df_ex = pd.read_excel(XLSX, sheet_name='Data Extraction')
df_ex['_norm'] = df_ex['Title'].apply(norm_title)

yes_df = df_el[df_el['eligible'].str.lower() == 'yes'].copy()
yes_df['_norm'] = yes_df['title'].apply(norm_title)

papers = {}
for _, row in yes_df.iterrows():
    nt = row['_norm']
    pid_row = df_ex[df_ex['_norm'] == nt]
    pid = pid_row['ID'].iloc[0] if len(pid_row) else ''
    papers[nt] = {
        'pid':      pid,
        'title':    str(row['title']),
        'authors':  str(row.get('authors', '')),
        'year':     str(row.get('year', '')),
        'keywords': set(),
    }

# ── Source 1: Scopus CSV ──────────────────────────────────────────────────────
sc = pd.read_csv(RAW / 'mainsearch_scopus.csv')
sc['_norm'] = sc['Title'].apply(norm_title)
for _, row in sc.iterrows():
    nt = row['_norm']
    if nt not in papers: continue
    papers[nt]['keywords'].update(split_kw(row.get('Author Keywords', ''), ';'))
    if papers[nt]['year'] in ('', 'nan'):
        papers[nt]['year'] = str(row.get('Year', ''))

# ── Source 2: IEEE BibTeX ─────────────────────────────────────────────────────
for bib in sorted(RAW.glob('mainsearch_ieee_part*.bib')):
    for e in parse_bibtex(bib.read_text(encoding='utf-8', errors='replace')):
        nt = norm_title(e['title'])
        if nt not in papers: continue
        papers[nt]['keywords'].update(split_kw(e['keywords'], ';'))
        if papers[nt]['year'] in ('', 'nan'):
            papers[nt]['year'] = e['year']

# ── Source 3: EBSCO BibTeX ────────────────────────────────────────────────────
for e in parse_bibtex((RAW / 'mainsearch_ebsco.bibtex').read_text(encoding='utf-8', errors='replace')):
    nt = norm_title(e['title'])
    if nt not in papers: continue
    papers[nt]['keywords'].update(split_kw(e['keywords'], ';'))

# ── Source 4: ScienceDirect RIS ───────────────────────────────────────────────
ris_lines = (RAW / 'mainsearch_sciencedirect.ris').read_text(encoding='utf-8', errors='replace').splitlines()
cur_title, cur_kws, cur_year = '', [], ''
for line in ris_lines + ['ER  - ']:
    if line.startswith('T1  - '):
        cur_title = line[6:].strip()
    elif line.startswith('KW  - '):
        kw = line[6:].strip().lower()
        if kw and not _NOISE.match(kw):
            cur_kws.append(kw)
    elif line.startswith('PY  - '):
        cur_year = line[6:].strip()[:4]
    elif line.startswith('ER  - ') and cur_title:
        nt = norm_title(cur_title)
        if nt in papers and cur_kws:
            papers[nt]['keywords'].update(cur_kws)
        if nt in papers and papers[nt]['year'] in ('', 'nan'):
            papers[nt]['year'] = cur_year
        cur_title, cur_kws, cur_year = '', [], ''

# ── Write RIS ─────────────────────────────────────────────────────────────────
with_kw = {nt: p for nt, p in papers.items() if p['keywords']}
without  = [p['pid'] for p in papers.values() if not p['keywords']]

with open(OUT, 'w', encoding='utf-8') as f:
    for nt, p in sorted(with_kw.items(), key=lambda x: x[1]['pid']):
        f.write('TY  - JOUR\n')
        f.write(f"TI  - {p['title']}\n")
        au_raw = p['authors']
        for au in re.split(r',\s*(?=[A-Z])', au_raw)[:10]:  # cap at 10 authors
            if au.strip():
                f.write(f"AU  - {au.strip()}\n")
        year = p['year'] if p['year'] and p['year'] != 'nan' else ''
        if year:
            f.write(f"PY  - {year}\n")
        for kw in sorted(p['keywords']):
            f.write(f"KW  - {kw}\n")
        f.write('ER  - \n\n')

print(f"RIS file written: {OUT.name}")
print(f"Papers included:  {len(with_kw)} / {len(papers)}")
print(f"Papers excluded (no keywords): {len(without)} — {sorted(without)}")
print()

from collections import Counter
all_kw = [kw for p in with_kw.values() for kw in p['keywords']]
freq = Counter(all_kw)
appearing_2plus = sum(1 for n in freq.values() if n >= 2)
print(f"Unique keywords: {len(freq)}  |  Appearing 2+ times: {appearing_2plus}")
print()
print("Top 15:")
for kw, n in freq.most_common(15):
    print(f"  {n:3d}  {kw}")
