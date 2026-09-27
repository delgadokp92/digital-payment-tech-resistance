"""
Search 2 — merge + deduplicate Scopus and OpenAlex records.

Inputs:
  corpus/raw/search2_scopus.bib      Scopus export (journal articles, 2016–2026, English, final, no OA filter)
  corpus/raw/search2_openalex.csv    output of 29_search2_openalex.py
  corpus/eligibility_review.xlsx     Search 1 decisions (Eligibility sheet) — carried over where matched

Dedup: DOI first, then normalised title. Scopus metadata is preferred when a record is in both.

Output:
  corpus/search2_merged.csv   one row per unique record, with source flags and any Search 1 decision
"""

import sys, re
from pathlib import Path
import pandas as pd

sys.stdout.reconfigure(encoding='utf-8')

BASE = Path(Path(__file__).resolve().parent.parent)
RAW  = BASE / 'corpus' / 'raw'
XLSX = BASE / 'corpus' / 'eligibility_review.xlsx'
OUT  = BASE / 'corpus' / 'search2_merged.csv'


def norm_title(t):
    t = str(t or '').lower()
    t = re.sub(r'[^\w\s]', ' ', t)
    return re.sub(r'\s+', ' ', t).strip()


def norm_doi(d):
    d = str(d or '').lower().strip()
    d = re.sub(r'^https?://(dx\.)?doi\.org/', '', d)
    return '' if d in ('', 'nan', 'none') else d


def parse_bib(path):
    """Minimal BibTeX parser for the Scopus export (fields are brace-delimited, one per line)."""
    text = path.read_text(encoding='utf-8')
    rows = []
    for entry in re.split(r'\n@', text)[1:]:
        fields = dict(re.findall(r'^\s*(\w+)\s*=\s*\{(.*)\},?\s*$', entry, flags=re.M))
        rows.append({
            'title':    fields.get('title', ''),
            'authors':  fields.get('author', '').replace(' and ', '; '),
            'year':     int(fields['year']) if fields.get('year', '').isdigit() else None,
            'source':   fields.get('journal', ''),
            'doi':      fields.get('doi', ''),
            'abstract': re.sub(r'\s*©.*$', '', fields.get('abstract', '')).strip(),
            'keywords': fields.get('author_keywords', ''),
            'note':     fields.get('note', ''),
        })
    return pd.DataFrame(rows)


def main():
    sc = parse_bib(RAW / 'search2_scopus.bib')
    sc['in_scopus'] = True
    sc['is_oa'] = sc.note.str.contains('Open Access', na=False)
    oa = pd.read_csv(RAW / 'search2_openalex.csv').drop_duplicates('openalex_id')
    oa['in_openalex'] = True
    print(f'Scopus: {len(sc)}  |  OpenAlex: {len(oa)}  |  total before dedup: {len(sc) + len(oa)}')

    for df in (sc, oa):
        df['doi_n'] = df.doi.map(norm_doi)
        df['title_n'] = df.title.map(norm_title)
    sc = sc.drop_duplicates('title_n')

    # match OpenAlex → Scopus on DOI, then title
    sc_doi, sc_title = set(sc.doi_n) - {''}, set(sc.title_n)
    in_sc = oa.doi_n.isin(sc_doi) | oa.title_n.isin(sc_title)
    matched_doi = set(oa.loc[in_sc, 'doi_n']) - {''}
    matched_title = set(oa.loc[in_sc, 'title_n'])
    sc['in_openalex'] = sc.doi_n.isin(matched_doi) | sc.title_n.isin(matched_title)

    oa_only = oa[~in_sc].copy()
    oa_only['in_scopus'] = False
    oa_only = oa_only.drop_duplicates('title_n')
    cols = ['title', 'authors', 'year', 'source', 'doi', 'abstract', 'keywords', 'is_oa',
            'in_scopus', 'in_openalex', 'doi_n', 'title_n']
    merged = pd.concat([sc[cols], oa_only[cols]], ignore_index=True)
    print(f'Duplicates removed: {len(sc) + len(oa) - len(merged)}  |  unique records: {len(merged)}')
    print(f'  both: {(merged.in_scopus & merged.in_openalex).sum()}  '
          f'Scopus only: {(merged.in_scopus & ~merged.in_openalex).sum()}  '
          f'OpenAlex only: {(~merged.in_scopus).sum()}')

    # carry over Search 1 decisions
    el = pd.read_excel(XLSX, sheet_name='Eligibility')
    el['doi_n'], el['title_n'] = el.doi.map(norm_doi), el.title.map(norm_title)
    by_doi = el[el.doi_n != ''].drop_duplicates('doi_n').set_index('doi_n')
    by_title = el.drop_duplicates('title_n').set_index('title_n')

    def prior(r, col):
        if r.doi_n and r.doi_n in by_doi.index:
            return by_doi.at[r.doi_n, col]
        if r.title_n in by_title.index:
            return by_title.at[r.title_n, col]
        return None

    merged['search1_eligible'] = [prior(r, 'eligible') for r in merged.itertuples()]
    merged['search1_reason'] = [prior(r, 'exclusion_reason') for r in merged.itertuples()]
    merged['has_abstract'] = merged.abstract.fillna('').str.len() > 50
    print(f'Previously assessed in Search 1: {merged.search1_eligible.notna().sum()} '
          f'(YES: {(merged.search1_eligible == "yes").sum()})')
    print(f'New records needing screening: {merged.search1_eligible.isna().sum()}  '
          f'| without abstract: {(merged.search1_eligible.isna() & ~merged.has_abstract).sum()}')

    merged.drop(columns=['doi_n', 'title_n']).to_csv(OUT, index=False, encoding='utf-8-sig')
    print(f'Wrote {OUT.relative_to(BASE)}')


if __name__ == '__main__':
    main()
