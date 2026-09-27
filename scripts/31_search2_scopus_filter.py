"""
Search 2 — journal quality filter + screening workbook.

Quality criterion (E9): records found only via OpenAlex are retained only if their journal is
indexed in Scopus, as listed in the SCImago Journal Rank 2025 export. Scopus-retrieved records
pass by definition. Every record also gets its SJR best quartile where the journal can be matched.

Matching: ISSN first (fetched from OpenAlex, cached), then normalised journal title.

Inputs:
  corpus/search2_merged.csv                    output of 30_search2_merge.py
  corpus/raw/search2_openalex.csv              output of 29_search2_openalex.py (OpenAlex IDs)
  corpus/raw/scimagojr_2025.csv                SCImago export (semicolon-separated)
  corpus/search2_screening_batches/*.csv       AI title/abstract screening decisions
  corpus/search2_screen_trial50.xlsx           calibration trial decisions

Outputs:
  corpus/raw/search2_openalex_issn.csv         cached ISSNs per OpenAlex work
  corpus/search2_screening.xlsx                screening workbook (Summary / Yes / No sample / Reviews / All)
"""

import sys, re, json, glob, urllib.request, urllib.parse
from pathlib import Path
import pandas as pd

sys.stdout.reconfigure(encoding='utf-8')

BASE   = Path(Path(__file__).resolve().parent.parent)
RAW    = BASE / 'corpus' / 'raw'
MERGED = BASE / 'corpus' / 'search2_merged.csv'
SJR    = RAW / 'scimagojr_2025.csv'
ISSN_CACHE = RAW / 'search2_openalex_issn.csv'
OUT    = BASE / 'corpus' / 'search2_screening.xlsx'


def norm_title(t):
    t = str(t or '').lower()
    t = re.sub(r'[^\w\s]', ' ', t)
    return re.sub(r'\s+', ' ', t).strip()


def norm_journal(j):
    j = str(j or '').lower().replace('&', ' and ')
    j = re.sub(r'\(.*?\)', ' ', j)             # "Sustainability (Switzerland)" → "sustainability"
    j = re.sub(r'[^\w\s]', ' ', j)
    j = re.sub(r'^the\s+', '', j.strip())
    return re.sub(r'\s+', ' ', j).strip()


def fetch_issns(ids):
    """ISSNs of each work's primary source, from the OpenAlex API (50 IDs per request)."""
    rows = []
    for i in range(0, len(ids), 50):
        chunk = ids[i:i + 50]
        url = 'https://api.openalex.org/works?' + urllib.parse.urlencode(
            {'filter': 'openalex_id:' + '|'.join(chunk), 'per-page': 50,
             'select': 'id,primary_location'})
        with urllib.request.urlopen(url, timeout=60) as r:
            for w in json.load(r)['results']:
                src = (w.get('primary_location') or {}).get('source') or {}
                rows.append({'openalex_id': w['id'].rsplit('/', 1)[-1],
                             'issns': ';'.join(src.get('issn') or [])})
        print(f'  ISSNs fetched {min(i + 50, len(ids))}/{len(ids)}')
    return pd.DataFrame(rows)


def load_screening():
    o = pd.concat([pd.read_csv(f) for f in sorted(glob.glob(str(BASE / 'corpus' / 'search2_screening_batches' / 'batch*_out.csv')))])
    tr = pd.read_excel(BASE / 'corpus' / 'search2_screen_trial50.xlsx')
    tr = tr[['rid', 'ai_eligible', 'ai_code', 'ai_reason', 'calibration_flag']].rename(columns={'calibration_flag': 'flag'})
    o = pd.concat([o, tr])
    o['ai_eligible'] = o.ai_eligible.str.lower().str.strip()
    o['ai_code'] = o.ai_code.fillna('')
    assert o.rid.is_unique
    return o


def main():
    m = pd.read_csv(MERGED)

    # ── SCImago lookup tables ──
    sjr = pd.read_csv(SJR, sep=';', dtype=str)
    sjr = sjr[sjr.Type.str.lower().isin(['journal', 'trade journal'])]
    by_issn, by_title = {}, {}
    for _, r in sjr.iterrows():
        info = (r['Title'], r['SJR Best Quartile'])
        for s in str(r['Issn']).split(','):
            s = s.strip().upper()
            if len(s) == 8:
                by_issn[s] = info
        by_title.setdefault(norm_journal(r['Title']), info)
    print(f'SCImago journals: {len(sjr)}')

    # ── ISSNs for OpenAlex records (cached) ──
    oa = pd.read_csv(RAW / 'search2_openalex.csv').drop_duplicates('openalex_id')
    oa['title_n'] = oa.title.map(norm_title)
    if ISSN_CACHE.exists():
        iss = pd.read_csv(ISSN_CACHE, dtype=str).fillna('')
    else:
        iss = fetch_issns(oa.openalex_id.tolist())
        iss.to_csv(ISSN_CACHE, index=False)
    oa = oa.merge(iss, on='openalex_id', how='left')
    issn_by_title = oa.drop_duplicates('title_n').set_index('title_n').issns.fillna('')

    def lookup(r):
        for s in str(issn_by_title.get(norm_title(r.title), '')).split(';'):
            s = s.replace('-', '').strip().upper()
            if s in by_issn:
                return by_issn[s] + ('issn',)
        hit = by_title.get(norm_journal(r.source))
        return hit + ('title',) if hit else (None, None, None)

    look = [lookup(r) for r in m.itertuples()]
    m['sjr_title'], m['sjr_quartile'], m['sjr_match'] = zip(*look)
    m['scopus_indexed'] = m.in_scopus | m.sjr_title.notna()

    # ── screening decisions ──
    d = m.merge(load_screening(), on='rid', how='left')
    d['database'] = d.in_scopus.map({True: 'Scopus', False: 'OpenAlex only'})
    carried = d.search1_eligible.notna()
    d.loc[carried, 'ai_eligible'] = d.loc[carried, 'search1_eligible']
    d.loc[carried, 'ai_code'] = d.loc[carried, 'search1_reason'].fillna('')
    d.loc[carried, 'ai_reason'] = 'Search 1 decision carried over'

    # E9 applies before content screening in the PRISMA flow, so it overrides the AI decision
    e9 = ~d.scopus_indexed & ~carried
    d['pre_e9_eligible'] = d.ai_eligible
    d.loc[e9, 'ai_eligible'] = 'no'
    d.loc[e9, 'ai_code'] = 'E9'
    d.loc[e9, 'ai_reason'] = 'Journal not indexed in Scopus (SCImago 2025)'
    for c in ('your_decision', 'your_code', 'your_note'):
        d[c] = ''

    cols = ['rid', 'database', 'year', 'title', 'source', 'sjr_quartile', 'doi', 'ai_eligible', 'ai_code',
            'ai_reason', 'flag', 'your_decision', 'your_code', 'your_note', 'abstract', 'authors', 'is_oa']
    new = d[~carried]
    yes = new[new.ai_eligible == 'yes'].sort_values(['database', 'rid'])
    no = new[(new.ai_eligible == 'no') & (new.ai_code != 'E9')]
    no_sample = pd.concat([g.sample(frac=0.1, random_state=7) for _, g in no.groupby('database')])
    reviews = new[new.ai_code == 'E7']

    oa_only = d[~d.in_scopus]
    summary = pd.DataFrame({'item': [
        'Records (unique, after dedup)',
        'OpenAlex-only records',
        '  in Scopus-indexed journals (kept)',
        '  not Scopus-indexed -> E9',
        '    of which AI had marked yes',
        'Carried over from Search 1',
        'Newly screened (content)',
        '  AI yes -> sheet "Yes - verify all"',
        '  AI no (excl. E9)',
        'No sample for agreement check (10%, stratified)',
        'Included papers carried over from Search 1',
    ], 'n': [
        len(d), len(oa_only), oa_only.scopus_indexed.sum(), e9.sum(),
        (e9 & (d.pre_e9_eligible == 'yes')).sum(), carried.sum(), (~carried & ~e9).sum(),
        len(yes), len(no), len(no_sample), (d.search1_eligible == 'yes').sum(),
    ]})
    with pd.ExcelWriter(OUT) as w:
        summary.to_excel(w, sheet_name='Summary', index=False)
        yes[cols].to_excel(w, sheet_name='Yes - verify all', index=False)
        no_sample[cols].to_excel(w, sheet_name='No sample - verify', index=False)
        reviews[cols].to_excel(w, sheet_name='Reviews (E7)', index=False)
        d[cols + ['pre_e9_eligible', 'search1_eligible', 'in_scopus', 'in_openalex',
                  'scopus_indexed', 'sjr_title', 'sjr_match']].to_excel(w, sheet_name='All records', index=False)
    print(summary.to_string(index=False))
    print('\nSJR quartile of AI-yes papers:', yes.sjr_quartile.fillna('unmatched').value_counts().to_dict())
    print(f'Wrote {OUT.relative_to(BASE)}')


if __name__ == '__main__':
    main()
