"""
Search 2 — finalise title/abstract screening: resolve decisions, write the included list and PRISMA counts.

Decision precedence per record:
  1. author decision on sheet "Borderline - decide"
  2. author decision on sheets "Yes - verify all" / "No sample - verify"
  3. AI decision (two agreeing passes), incl. E9 journal filter from 31_search2_scopus_filter.py
  4. Search 1 decision for carried-over records, except journals without an SJR quartile (E9)

Inputs:
  corpus/search2_screening.xlsx      screening workbook (with author decisions)
  corpus/eligibility_review.xlsx     Search 1 Data Extraction sheet (to map carried-over papers to P IDs)
  corpus/raw/search2_openalex.csv    OA status/URL for full-text retrieval

Outputs:
  corpus/search2_included.csv        records included after title/abstract screening (full-text stage input)
  corpus/search2_final_decisions.csv every record with its final decision and code
  results/prisma_search2.txt         PRISMA 2020 flow counts
"""

import sys, re
from pathlib import Path
import pandas as pd

sys.stdout.reconfigure(encoding='utf-8')

BASE = Path(Path(__file__).resolve().parent.parent)
WB   = BASE / 'corpus' / 'search2_screening.xlsx'
XLSX = BASE / 'corpus' / 'eligibility_review.xlsx'

# Author decisions left without a code, or coded inconsistently with the code definitions
CODE_FIXES = {
    'S2_0430': 'E3',   # no code given; service-provider perspective + secondary sources
    'S2_0481': 'E4',   # no code given; research-in-progress proposal, no data
    'S2_0494': 'E3',   # no code given; government-led initiative
    'S2_0048': 'E1',   # coded E9, but journal is ranked (Finance India, Q4)
    'S2_0020': 'E3',   # coded E7, but empirical survey; levy-policy focus
    'S2_0115': 'E9',   # P28: Search 1 code E8 (OA mismatch) is void without the OA filter; journal unranked
}
DUPLICATES = {'S2_0915': 'S2_0849'}   # found during screening; same paper
# OpenAlex lists these under JAIS, but they have no DOI and resolve to AIS conference proceedings (AMCIS)
NOT_JOURNAL = {'S2_0434', 'S2_0476'}


def norm(t):
    return re.sub(r'\s+', ' ', re.sub(r'[^\w\s]', ' ', str(t or '').lower())).strip()


def unranked(q):
    return pd.isna(q) or str(q).strip() in ('', '-', 'nan')


def author_decisions(x):
    out = {}
    for sh in ('Yes - verify all', 'No sample - verify', 'Borderline - decide'):   # later sheets win
        df = x[sh]
        for r in df.itertuples():
            dec = str(r.your_decision or '').strip().lower() if not pd.isna(r.your_decision) else ''
            if dec in ('yes', 'no'):
                code = '' if pd.isna(r.your_code) else str(r.your_code).strip()
                out[r.rid] = (dec, code)
    return out


def main():
    x = pd.read_excel(WB, sheet_name=None)
    a = x['All records'].copy()
    auth = author_decisions(x)

    a['final'], a['final_code'], a['decided_by'] = a.ai_eligible, a.ai_code.fillna(''), 'AI (two passes)'
    carried = a.search1_eligible.notna()
    a.loc[carried, 'decided_by'] = 'Search 1'
    a.loc[a.ai_code == 'E9', 'decided_by'] = 'E9 journal filter'

    for rid, (dec, code) in auth.items():
        i = a.index[a.rid == rid][0]
        a.at[i, 'final'], a.at[i, 'final_code'], a.at[i, 'decided_by'] = dec, ('' if dec == 'yes' else code), 'Author'
    for rid, code in CODE_FIXES.items():
        a.loc[(a.rid == rid) & (a.final == 'no'), 'final_code'] = code

    # E9 (b): journals without an SJR quartile, applied to every still-included record incl. carried-over
    e9b = (a.final == 'yes') & a.sjr_quartile.map(unranked)
    a.loc[e9b, ['final', 'final_code', 'decided_by']] = ['no', 'E9', 'E9 unranked journal']

    a.loc[a.rid.isin(NOT_JOURNAL), ['final', 'final_code', 'decided_by']] = ['no', 'E5', 'Not a journal article']
    for dup in DUPLICATES:
        a.loc[a.rid == dup, ['final', 'final_code', 'decided_by']] = ['no', 'DUP', 'Duplicate']
    a.loc[a.final_code == 'nan', 'final_code'] = ''
    assert a.final.isin(['yes', 'no']).all(), a[~a.final.isin(['yes', 'no'])].rid.tolist()

    # map carried-over papers to Search 1 P IDs
    # (only P01–P56: rows P57+ are Search 2 papers appended by 35_search2_to_master.py)
    de = pd.read_excel(XLSX, sheet_name='Data Extraction')
    de = de[de.ID.str.fullmatch(r'P\d+') & (de.ID.str[1:].astype(int) <= 56)]
    pid = dict(zip(de.Title.map(norm), de.ID))
    a['search1_id'] = a.title.map(norm).map(pid)

    oa = pd.read_csv(BASE / 'corpus' / 'raw' / 'search2_openalex.csv').drop_duplicates('openalex_id')
    oa_url = dict(zip(oa.title.map(norm), oa.oa_url.fillna('')))
    a['oa_url'] = a.title.map(norm).map(oa_url).fillna('')

    inc = a[a.final == 'yes'].copy()
    pdfs = {p.name[:3]: p.name for p in (BASE / 'corpus' / 'pdfs').glob('P*.pdf')}
    inc['pdf_on_file'] = inc.search1_id.map(lambda p: pdfs.get(p, '') if isinstance(p, str) else '')
    inc['fulltext_status'] = inc.apply(
        lambda r: 'have PDF' if r.pdf_on_file else ('open access - download' if r.is_oa or r.oa_url else 'request via library'),
        axis=1)
    cols = ['rid', 'search1_id', 'year', 'title', 'authors', 'source', 'sjr_quartile', 'doi',
            'is_oa', 'oa_url', 'pdf_on_file', 'fulltext_status', 'decided_by']
    inc.sort_values(['fulltext_status', 'rid'])[cols].to_csv(BASE / 'corpus' / 'search2_included.csv',
                                                            index=False, encoding='utf-8-sig')
    a[['rid', 'search1_id', 'database', 'title', 'source', 'sjr_quartile', 'final', 'final_code',
       'decided_by']].to_csv(BASE / 'corpus' / 'search2_final_decisions.csv', index=False, encoding='utf-8-sig')

    # ── PRISMA 2020 counts ──
    scopus_n, openalex_n = 389, 1437
    dup_n = scopus_n + openalex_n - len(a) + len(DUPLICATES)
    e9a = (a.decided_by == 'E9 journal filter').sum()
    screened = len(a) - len(DUPLICATES) - e9a
    excl = a[(a.final == 'no') & ~a.decided_by.isin(['E9 journal filter', 'Duplicate'])]
    by_code = excl.final_code.replace('', 'uncoded').value_counts().to_dict()
    ft = inc.fulltext_status.value_counts().to_dict()
    lines = [
        'PRISMA 2020 — Search 2 (title/abstract stage)',
        f'Identified: Scopus {scopus_n} + OpenAlex {openalex_n} = {scopus_n + openalex_n}',
        f'Duplicates removed: {dup_n}',
        f'Removed before screening — OpenAlex-only record, journal not Scopus-indexed (E9): {e9a}',
        f'Records screened (title/abstract): {screened}',
        f'  of which decisions carried over from Search 1: {carried.sum()}',
        f'Records excluded: {len(excl)}  ' + str(dict(sorted(by_code.items()))),
        f'Reports sought for retrieval (full-text stage): {len(inc)}',
        f'  full-text status: {ft}',
        f'  carried-over Search 1 papers still included: {inc.search1_id.notna().sum()}',
        f'  new papers: {inc.search1_id.isna().sum()}',
        f'Decided by: {inc.decided_by.value_counts().to_dict()}',
    ]
    (BASE / 'results' / 'prisma_search2.txt').write_text('\n'.join(lines) + '\n', encoding='utf-8')
    print('\n'.join(lines))
    dropped = a[a.search1_id.notna() & (a.search1_eligible == 'yes') & (a.final == 'no')]
    print('\nSearch 1 corpus papers now excluded:', dropped[['search1_id', 'final_code']].values.tolist())
    print('Quartiles of included:', inc.sjr_quartile.fillna('Scopus, unmatched').value_counts().to_dict())


if __name__ == '__main__':
    main()
