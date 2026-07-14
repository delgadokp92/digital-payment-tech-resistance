"""
Stage 6 — VOSviewer keyword co-occurrence prep.

Extracts author keywords for all 53 YES papers from four raw source files:
  - corpus/raw/mainsearch_scopus.csv        (Author Keywords column)
  - corpus/raw/mainsearch_ieee_part1-4.bib  (keywords field)
  - corpus/raw/mainsearch_ebsco.bibtex      (keywords field)
  - corpus/raw/mainsearch_sciencedirect.ris (KW field)

Outputs:
  results/vosviewer_corpus.bib     BibTeX file → load into VOSviewer
  results/vosviewer_keywords.csv   keyword frequency table (for reference)
"""

import sys, re, csv
from pathlib import Path
import pandas as pd

sys.stdout.reconfigure(encoding='utf-8')

BASE = Path(r"D:\Research & Publications\review_DigPay-techResistance")
XLSX = BASE / 'corpus' / 'eligibility_review.xlsx'
RAW  = BASE / 'corpus' / 'raw'
OUT  = BASE / 'results'

# ── helpers ───────────────────────────────────────────────────────────────────
def norm_title(t):
    """Normalise title for matching: lowercase, collapse whitespace, strip punctuation."""
    t = str(t or '').lower().strip()
    t = re.sub(r'[^\w\s]', ' ', t)
    return re.sub(r'\s+', ' ', t).strip()

# NAICS / EBSCO industry-code noise to drop (not author-assigned research keywords)
_NOISE = re.compile(
    r'^(all other|electronic shopping|rv \(|recreational|bed-and-breakfast|'
    r'convention and visitor|casino hotel|hotel|financial transaction|'
    r'naics|sic |accommodation|campground|amusement|informa uk)', re.I)

def split_keywords(raw_kw, sep=';'):
    """Split keyword string; return cleaned lowercase list, filtering EBSCO NAICS noise."""
    if not raw_kw or pd.isnull(raw_kw):
        return []
    parts = re.split(r'[;,]' if sep == 'any' else sep, str(raw_kw))
    result = []
    for k in parts:
        k = k.strip().lower()
        if k and len(k) > 1 and not _NOISE.match(k):
            result.append(k)
    return result

# ── 1. Load YES paper titles from Eligibility sheet ───────────────────────────
df_el = pd.read_excel(XLSX, sheet_name='Eligibility')
yes_df = df_el[df_el['eligible'].str.lower() == 'yes'].copy()
yes_df['_norm'] = yes_df['title'].apply(norm_title)
yes_titles = set(yes_df['_norm'])
print(f"YES papers to find keywords for: {len(yes_df)}")

# Load Data Extraction for Paper IDs and years
df_ex = pd.read_excel(XLSX, sheet_name='Data Extraction')
df_ex['_norm'] = df_ex['Title'].apply(norm_title)
id_map = dict(zip(df_ex['_norm'], df_ex['ID']))         # norm_title → PID
year_map = {}  # will fill from sources

# Store: norm_title → {keywords set, author, year, pid}
papers = {}
for _, row in yes_df.iterrows():
    nt = row['_norm']
    pid = id_map.get(nt, '')
    papers[nt] = {
        'pid':      pid,
        'title':    str(row['title']),
        'authors':  str(row.get('authors', '')),
        'year':     str(row.get('year', '')),
        'keywords': set(),
        'sources':  [],
    }

# ── 2. Scopus CSV ─────────────────────────────────────────────────────────────
sc = pd.read_csv(RAW / 'mainsearch_scopus.csv')
sc['_norm'] = sc['Title'].apply(norm_title)
for _, row in sc.iterrows():
    nt = row['_norm']
    if nt not in papers:
        continue
    kws = split_keywords(row.get('Author Keywords', ''), sep=';')
    if kws:
        papers[nt]['keywords'].update(kws)
        papers[nt]['sources'].append('Scopus')
    if not papers[nt]['year'] or papers[nt]['year'] == 'nan':
        papers[nt]['year'] = str(row.get('Year', ''))

print(f"After Scopus: {sum(1 for p in papers.values() if p['keywords'])} papers have keywords")

# ── 3. IEEE BibTeX files ──────────────────────────────────────────────────────
ENTRY_RE = re.compile(r'@\w+\{[^}]*(?:\{[^}]*\}[^}]*)?\}', re.S)

def parse_bibtex_entries(text):
    """Yield dicts with title and keywords from a BibTeX string."""
    entries = re.split(r'(?=@\w+\{)', text)
    for entry in entries:
        if not entry.strip().startswith('@'):
            continue
        # Use negative lookbehind to avoid matching 'booktitle'
        title_m = re.search(r'(?<![a-z])title\s*=\s*\{(.+?)\}', entry, re.S | re.I)
        kw_m    = re.search(r'(?<![a-z])keywords\s*=\s*\{(.+?)\}', entry, re.S | re.I)
        auth_m  = re.search(r'(?<![a-z])author\s*=\s*\{(.+?)\}', entry, re.S | re.I)
        year_m  = re.search(r'(?<![a-z])year\s*=\s*\{?(\d{4})\}?', entry, re.S | re.I)
        if title_m:
            yield {
                'title':    title_m.group(1).strip(),
                'keywords': kw_m.group(1).strip() if kw_m else '',
                'authors':  auth_m.group(1).strip() if auth_m else '',
                'year':     year_m.group(1).strip() if year_m else '',
            }

for bib_file in sorted(RAW.glob('mainsearch_ieee_part*.bib')):
    txt = bib_file.read_text(encoding='utf-8', errors='replace')
    for entry in parse_bibtex_entries(txt):
        nt = norm_title(entry['title'])
        if nt not in papers:
            continue
        kws = split_keywords(entry['keywords'], sep=';')
        if kws:
            papers[nt]['keywords'].update(kws)
            papers[nt]['sources'].append('IEEE')
        if not papers[nt]['year'] or papers[nt]['year'] == 'nan':
            papers[nt]['year'] = entry['year']

print(f"After IEEE:   {sum(1 for p in papers.values() if p['keywords'])} papers have keywords")

# ── 4. EBSCO BibTeX ───────────────────────────────────────────────────────────
ebsco_txt = (RAW / 'mainsearch_ebsco.bibtex').read_text(encoding='utf-8', errors='replace')
for entry in parse_bibtex_entries(ebsco_txt):
    nt = norm_title(entry['title'])
    if nt not in papers:
        continue
    kws = split_keywords(entry['keywords'], sep=';')
    if kws:
        papers[nt]['keywords'].update(kws)
        papers[nt]['sources'].append('EBSCO')

print(f"After EBSCO:  {sum(1 for p in papers.values() if p['keywords'])} papers have keywords")

# ── 5. ScienceDirect RIS ─────────────────────────────────────────────────────
ris_lines = (RAW / 'mainsearch_sciencedirect.ris').read_text(encoding='utf-8', errors='replace').splitlines()
current_title, current_kws, current_year = '', [], ''
for line in ris_lines + ['ER  - ']:
    if line.startswith('T1  - '):
        current_title = line[6:].strip()
    elif line.startswith('KW  - '):
        current_kws.append(line[6:].strip().lower())
    elif line.startswith('PY  - '):
        current_year = line[6:].strip()[:4]
    elif line.startswith('ER  - ') and current_title:
        nt = norm_title(current_title)
        if nt in papers and current_kws:
            papers[nt]['keywords'].update(current_kws)
            papers[nt]['sources'].append('SD')
        if nt in papers and (not papers[nt]['year'] or papers[nt]['year'] == 'nan'):
            papers[nt]['year'] = current_year
        current_title, current_kws, current_year = '', [], ''

print(f"After SD:     {sum(1 for p in papers.values() if p['keywords'])} papers have keywords")

# ── 6. Report coverage ────────────────────────────────────────────────────────
no_kw = [p['pid'] for p in papers.values() if not p['keywords']]
print(f"\nPapers WITHOUT keywords: {len(no_kw)} — {sorted(no_kw)}")

# ── 7. Write VOSviewer BibTeX ─────────────────────────────────────────────────
bib_path = OUT / 'vosviewer_corpus.bib'
with open(bib_path, 'w', encoding='utf-8') as f:
    for nt, p in sorted(papers.items(), key=lambda x: x[1]['pid']):
        pid   = p['pid'] or nt[:20].replace(' ', '_')
        title = p['title'].replace('{', '').replace('}', '')
        auth  = p['authors'][:120] if p['authors'] else 'Unknown'
        year  = p['year'] if p['year'] and p['year'] != 'nan' else '0000'
        kw_str = '; '.join(sorted(p['keywords']))
        f.write(f'@article{{{pid},\n')
        f.write(f'  author   = {{{auth}}},\n')
        f.write(f'  title    = {{{title}}},\n')
        f.write(f'  year     = {{{year}}},\n')
        if kw_str:
            f.write(f'  keywords = {{{kw_str}}},\n')
        f.write('}\n\n')

print(f"\nBibTeX written: {bib_path.name}  ({sum(1 for p in papers.values() if p['keywords'])} papers with keywords)")

# ── 8. Keyword frequency table ────────────────────────────────────────────────
from collections import Counter
all_kws = []
for p in papers.values():
    all_kws.extend(p['keywords'])

freq = Counter(all_kws)
kw_rows = [{'Keyword': kw, 'Frequency': n} for kw, n in freq.most_common()]
df_kw = pd.DataFrame(kw_rows)
df_kw.to_csv(OUT / 'vosviewer_keywords.csv', index=False, encoding='utf-8-sig')

print(f"Keyword frequency CSV written: vosviewer_keywords.csv")
print(f"Unique keywords: {len(freq)}  |  Keywords appearing 2+ times: {sum(1 for n in freq.values() if n >= 2)}")
print(f"\nTop 20 keywords:")
for kw, n in freq.most_common(20):
    print(f"  {n:3d}  {kw}")
