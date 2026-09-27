"""
Stage 6 (Search 2) — author-keyword file for VOSviewer co-occurrence mapping of the 88-paper corpus.

Keyword source per paper, in order of preference:
  1. Scopus author keywords (corpus/raw/search2_scopus.bib)
  2. Search 1 keywords already assembled by 20_vosviewer_prep.py (results/vosviewer_corpus.bib)
  3. the 'Keywords' line on the first page of the full-text PDF

Outputs (results/search2/):
  vosviewer_corpus.ris     RIS (author, title, year, journal, keywords) -> VOSviewer "reference manager files"
  vosviewer_corpus.bib     same content as BibTeX
  vosviewer_keywords.csv   keyword frequencies (normalised: lower case, plural/spelling variants merged)
  vosviewer_sources.csv    where each paper's keywords came from
"""

import sys, re, subprocess
from collections import Counter
from pathlib import Path
import pandas as pd

sys.stdout.reconfigure(encoding='utf-8')

BASE = Path(Path(__file__).resolve().parent.parent)
XLSX = BASE / 'corpus' / 'eligibility_review.xlsx'
OUT  = BASE / 'results' / 'search2'

# spelling/plural variants merged so co-occurrence counts are not split
SYNONYMS = {
    'mobile payments': 'mobile payment', 'm-payment': 'mobile payment', 'm-payments': 'mobile payment',
    'mobile payment services': 'mobile payment', 'mobile payment service': 'mobile payment',
    'mobile payment systems': 'mobile payment', 'mobile payment system': 'mobile payment', 'mps': 'mobile payment',
    'mobile wallets': 'mobile wallet', 'm-wallet': 'mobile wallet', 'digital wallets': 'digital wallet',
    'e-wallets': 'e-wallet', 'ewallet': 'e-wallet', 'digital payments': 'digital payment',
    'innovation resistance theory (irt)': 'innovation resistance theory', 'irt': 'innovation resistance theory',
    'innovation resistance': 'innovation resistance theory',
    'facial recognition payment (frp)': 'facial recognition payment', 'frp': 'facial recognition payment',
    'barriers': 'barrier', 'privacy concerns': 'privacy concern', 'inhibitors': 'inhibitor', 'covid-19 pandemic': 'covid-19', 'covid 19': 'covid-19',
    'structural equation modeling': 'sem', 'structural equation modelling': 'sem', 'pls-sem': 'sem',
    'status quo bias theory': 'status quo bias', 'push-pull-mooring': 'push-pull-mooring framework',
    'ppm': 'push-pull-mooring framework', 'utaut2': 'utaut', 'technology acceptance model': 'tam',
}


def norm_kw(k):
    k = re.sub(r'\s+', ' ', k.strip().strip('.').lower())
    k = re.sub(r'\s*\([^)]*\)$', '', k)                 # drop trailing abbreviations: '... (sem)'
    return SYNONYMS.get(k, k)


def norm_title(t):
    return re.sub(r'\s+', ' ', re.sub(r'[^\w\s]', ' ', str(t).lower())).strip()


def scopus_keywords():
    text = (BASE / 'corpus' / 'raw' / 'search2_scopus.bib').read_text(encoding='utf-8')
    out = {}
    for entry in re.split(r'\n@', text)[1:]:
        f = dict(re.findall(r'^\s*(\w+)\s*=\s*\{(.*)\},?\s*$', entry, flags=re.M))
        if f.get('author_keywords'):
            out[norm_title(f.get('title', ''))] = f['author_keywords'].split(';')
    return out


def search1_keywords():
    bib = BASE / 'results' / 'vosviewer_corpus.bib'
    out = {}
    for entry in re.split(r'\n@', bib.read_text(encoding='utf-8')):
        pid = re.search(r'\{(P\d+),', entry)
        kw = re.search(r'keywords\s*=\s*\{(.*)\}', entry)
        if pid and kw:
            out[pid.group(1)] = kw.group(1).split(';')
    return out


def pdf_keywords(pid, rid):
    pdfs = sorted((BASE / 'corpus' / 'pdfs').glob(f'{pid}_*.pdf')) + \
           (sorted((BASE / 'corpus' / 'pdfs').glob(f'{rid}_*.pdf')) if isinstance(rid, str) else [])
    for pdf in pdfs:
        t = subprocess.run(['pdftotext', '-l', '2', str(pdf), '-'], capture_output=True).stdout.decode('utf-8', 'ignore')
        m = re.search(r'Key\s*words?\s*[:\-—–]?\s*(.{5,400}?)(?:\n\s*\n|\n\s*(?:1\.?\s*)?Introduction|\n[A-Z][a-z]+ \d)',
                      t, flags=re.I | re.S)
        if m:
            block = re.split(r'paper\s*type', m.group(1), flags=re.I)[0]      # Emerald trailer
            parts = re.split(r'[;,·•\n]|\s{3,}', block)
            parts = [p for p in parts if 2 < len(p.strip()) < 60]
            if len(parts) >= 2:
                return parts
    return []


def main():
    ex = pd.read_excel(XLSX, sheet_name='Data Extraction')
    ex = ex[ex['Search 2 status'].astype(str).str.startswith('included')]
    es = pd.read_excel(XLSX, sheet_name='Eligibility Search2')
    rid_by_pid = dict(zip(es.P_ID, es.rid))
    sc, s1 = scopus_keywords(), search1_keywords()

    entries, ris, sources, counter = [], [], [], Counter()
    for r in ex.itertuples():
        kws, src = sc.get(norm_title(r.Title)), 'Scopus author keywords'
        if not kws:
            kws, src = s1.get(r.ID), 'Search 1 file'
        if not kws:
            kws, src = pdf_keywords(r.ID, rid_by_pid.get(r.ID)), 'PDF first page'
        kws = list(dict.fromkeys(norm_kw(k) for k in (kws or []) if k.strip()))
        if not kws:
            src = 'none found'
        counter.update(kws)
        sources.append({'ID': r.ID, 'source': src, 'n_keywords': len(kws), 'keywords': '; '.join(kws)})
        lines = [f'@article{{{r.ID},', f'  author   = {{{r.Authors}}},', f'  title    = {{{r.Title}}},',
                 f'  year     = {{{r.Year}}},']
        if kws:
            lines.append(f'  keywords = {{{"; ".join(kws)}}},')
        entries.append('\n'.join(lines) + '\n}\n')
        ris.append('\n'.join(['TY  - JOUR', f'ID  - {r.ID}']
                             + [f'AU  - {a.strip()}' for a in str(r.Authors).split(';') if a.strip()]
                             + [f'TI  - {r.Title}', f'PY  - {r.Year}', f'JO  - {r.Journal}']
                             + [f'KW  - {k}' for k in kws] + ['ER  - ', '']))

    (OUT / 'vosviewer_corpus.bib').write_text('\n'.join(entries), encoding='utf-8')
    (OUT / 'vosviewer_corpus.ris').write_text('\n'.join(ris), encoding='utf-8')   # VOSviewer: RIS import
    pd.DataFrame(sources).to_csv(OUT / 'vosviewer_sources.csv', index=False, encoding='utf-8-sig')
    freq = pd.DataFrame(counter.most_common(), columns=['keyword', 'occurrences'])
    freq.to_csv(OUT / 'vosviewer_keywords.csv', index=False, encoding='utf-8-sig')

    src = pd.DataFrame(sources)
    print(src.source.value_counts().to_string())
    print('No keywords:', src[src.source == 'none found'].ID.tolist())
    print(f'Distinct keywords: {len(freq)} | with >= 2 occurrences: {(freq.occurrences >= 2).sum()} '
          f'| >= 3: {(freq.occurrences >= 3).sum()}')
    print(freq.head(25).to_string(index=False))


if __name__ == '__main__':
    main()
