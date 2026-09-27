"""
Search 2 — write screening + full-text results into the master file corpus/eligibility_review.xlsx.

  * New sheet "Eligibility Search2": every Search 2 record with title/abstract and full-text decisions.
  * Sheet "Data Extraction": existing rows P01–P56 keep their values; a new column "Search 2 status" records
    whether each is still in the corpus. Newly included papers are appended as P57, P58, ... (rebuilt on
    every run, so the script is idempotent).
  * results/prisma_search2.txt gains the full-text stage.

A backup of the master file is written before any change: corpus/eligibility_review_backup_<date>.xlsx

Inputs:
  corpus/search2_final_decisions.csv       (32_search2_finalize.py)
  corpus/search2_included.csv              (32_search2_finalize.py)
  corpus/search2_fulltext_review.xlsx      full-text decisions + AI extraction (author decisions override)
"""

import sys, re, shutil
from datetime import date
from pathlib import Path
import pandas as pd
import openpyxl

sys.stdout.reconfigure(encoding='utf-8')

BASE  = Path(Path(__file__).resolve().parent.parent)
XLSX  = BASE / 'corpus' / 'eligibility_review.xlsx'
FT    = BASE / 'corpus' / 'search2_fulltext_review.xlsx'
PDFS  = BASE / 'corpus' / 'pdfs'

# Search 1 papers not retrieved by the Search 2 strings but eligible: PRISMA "identified via other methods"
OTHER_METHODS = {'P49': 'Journal article from Search 1 (ScienceDirect); not matched by Search 2 terms'}

EXTRACT_COLS = {'theory': 'Theory Framework', 'country': 'Country Context', 'method': 'Method',
                'sample_size': 'Sample Size', 'payment_type': 'Payment Type',
                'resistance_type': 'Resistance Type', 'resistance_drivers': 'Resistance Drivers',
                'key_finding': 'Key Finding'}


def short_authors(s):
    """'Widayani, Anna; Herijanto, Pudji' or 'Anna Widayani; Pudji Herijanto' -> 'Widayani A.; Herijanto P.'"""
    out = []
    for a in str(s or '').split(';'):
        a = a.strip()
        if not a:
            continue
        if ',' in a:
            last, first = [x.strip() for x in a.split(',', 1)]
        else:
            parts = a.split()
            last, first = parts[-1], ' '.join(parts[:-1])
        initials = ''.join(p[0] + '.' for p in re.split(r'[\s\-]+', first) if p)
        out.append(f'{last} {initials}'.strip())
    return '; '.join(out)


def ft_decisions():
    """AI full-text decisions + extraction (all batch files), overridden by author decisions on flagged rows."""
    ft = pd.concat([pd.read_csv(f) for f in sorted((BASE / 'corpus' / 'search2_fulltext_batches').glob('batch*.csv'))],
                   ignore_index=True)
    assert ft.rid.is_unique, 'record assessed in more than one full-text batch'
    flagged = pd.read_excel(FT, sheet_name='Flagged - decide').set_index('rid')
    ft['decision'], ft['code'], ft['note'] = ft.ft_eligible, ft.ft_code.fillna(''), ft.flag.fillna('')
    for i, r in ft.iterrows():
        if r.rid in flagged.index and str(flagged.at[r.rid, 'your_decision']).strip().lower() in ('yes', 'no'):
            ft.at[i, 'decision'] = flagged.at[r.rid, 'your_decision'].strip().lower()
            ft.at[i, 'code'] = '' if ft.at[i, 'decision'] == 'yes' else str(flagged.at[r.rid, 'your_code'])
            ft.at[i, 'note'] = str(flagged.at[r.rid, 'your_note']) if not pd.isna(flagged.at[r.rid, 'your_note']) else r.note
    return ft


def main():
    backup = XLSX.with_name(f'eligibility_review_backup_{date.today().isoformat()}.xlsx')
    if not backup.exists():
        shutil.copy2(XLSX, backup)

    fd = pd.read_csv(BASE / 'corpus' / 'search2_final_decisions.csv')
    inc = pd.read_csv(BASE / 'corpus' / 'search2_included.csv')
    ft = ft_decisions().set_index('rid')

    have = {p.name[:7] for p in PDFS.glob('S2_*.pdf')} | {p.name[:3] for p in PDFS.glob('P*.pdf')}
    inc_ids = set(inc.rid)

    def ft_status(r):
        if r.final != 'yes':
            return '', '', ''
        if isinstance(r.search1_id, str):
            return 'yes', '', 'Search 1 full-text decision carried over'
        if r.rid in ft.index:
            f = ft.loc[r.rid]
            return f.decision, f.code, f.note
        return 'pending', '', 'full text not yet retrieved'

    fd[['ft_decision', 'ft_code', 'ft_note']] = [ft_status(r) for r in fd.itertuples()]
    fd = fd.merge(inc[['rid', 'year', 'doi']], on='rid', how='left')

    # ── Data Extraction: status column for P01–P56, new rows P57+ ──
    wb = openpyxl.load_workbook(XLSX)
    ws = wb['Data Extraction']
    hdr = [c.value for c in ws[1]]
    if 'Search 2 status' not in hdr:
        ws.cell(1, len(hdr) + 1, 'Search 2 status')
        hdr.append('Search 2 status')
    col = {h: i + 1 for i, h in enumerate(hdr)}

    # P IDs already given to Search 2 papers are kept (downstream outputs use them); new papers get the next IDs
    prior_ids = {}
    if 'Eligibility Search2' in wb.sheetnames:
        for rid, pid in wb['Eligibility Search2'].iter_rows(min_row=2, max_col=2, values_only=True):
            if isinstance(pid, str) and re.fullmatch(r'P\d+', pid) and int(pid[1:]) >= 57:
                prior_ids[rid] = pid

    # drop previously appended rows (P57+) so reruns rebuild them
    for i in range(ws.max_row, 1, -1):
        pid = ws.cell(i, 1).value
        if isinstance(pid, str) and re.fullmatch(r'P\d+', pid) and int(pid[1:]) >= 57:
            ws.delete_rows(i)

    status_by_pid = {}
    for r in fd[fd.search1_id.notna()].itertuples():
        status_by_pid[r.search1_id] = 'included' if r.final == 'yes' else f'excluded ({r.final_code}) — {r.decided_by}'
    for i in range(2, ws.max_row + 1):
        pid = ws.cell(i, 1).value
        if pid in OTHER_METHODS:
            s = 'included — identified via other methods: ' + OTHER_METHODS[pid]
        else:
            s = status_by_pid.get(pid, 'excluded (E5) — conference paper; not retrieved by Search 2 (journal articles only)')
        ws.cell(i, col['Search 2 status'], s)

    new = fd[(fd.final == 'yes') & fd.search1_id.isna() & (fd.ft_decision == 'yes')].copy()
    new['pid_num'] = new.rid.map(lambda r: int(prior_ids[r][1:]) if r in prior_ids else None)
    next_id = max([56] + [int(p[1:]) for p in prior_ids.values()]) + 1
    for i in new.index[new.pid_num.isna()].sort_values(key=lambda ix: new.loc[ix, 'rid']):
        new.at[i, 'pid_num'], next_id = next_id, next_id + 1
    new = new.sort_values('pid_num')
    meta = inc.set_index('rid')
    id_map = {}
    for r in new.itertuples():
        f, m = ft.loc[r.rid], meta.loc[r.rid]
        pid = f'P{int(r.pid_num)}'
        id_map[r.rid] = pid
        row = {'ID': pid, 'Title': m.title, 'Authors': short_authors(m.authors), 'Year': int(m.year),
               'Journal': m.source, 'DOI': m.doi if isinstance(m.doi, str) else '',
               'Manual Check Notes': f'Search 2 record {r.rid}; AI full-text extraction — verify'
                                     + (f'. Flag: {f.note}' if f.note else ''),
               'Search 2 status': 'included (new in Search 2)'}
        for k, v in EXTRACT_COLS.items():
            row[v] = '' if pd.isna(f[k]) else f[k]
        ws.append([row.get(h, '') for h in hdr])

    # ── Eligibility Search2 sheet ──
    fd['P_ID'] = fd.search1_id.fillna(fd.rid.map(id_map))
    cols = ['rid', 'P_ID', 'database', 'year', 'title', 'source', 'sjr_quartile', 'doi', 'final', 'final_code',
            'decided_by', 'ft_decision', 'ft_code', 'ft_note']
    if 'Eligibility Search2' in wb.sheetnames:
        del wb['Eligibility Search2']
    es = wb.create_sheet('Eligibility Search2', 1)
    es.append(['rid', 'P_ID', 'database', 'year', 'title', 'source', 'sjr_quartile', 'doi', 'ta_decision',
               'ta_code', 'ta_decided_by', 'ft_decision', 'ft_code', 'ft_note'])
    for r in fd[cols].itertuples(index=False):
        es.append(['' if pd.isna(v) else v for v in r])
    wb.save(XLSX)

    # ── PRISMA full-text stage ──
    sought = fd[fd.final == 'yes']
    not_ret = (sought.ft_decision == 'pending').sum()
    assessed = sought[sought.ft_decision.isin(['yes', 'no'])]
    ft_excl = assessed[assessed.ft_decision == 'no'].ft_code.value_counts().to_dict()
    n_inc = (assessed.ft_decision == 'yes').sum()
    lines = [
        '', 'PRISMA 2020 — Search 2 (full-text stage)',
        f'Reports sought for retrieval: {len(sought)}',
        f'Reports not retrieved (so far): {not_ret}',
        f'Reports assessed for eligibility: {len(assessed)}',
        f'Reports excluded at full text: {sum(ft_excl.values())} {ft_excl}',
        f'Identified via other methods (Search 1, not matched by Search 2): {len(OTHER_METHODS)}',
        f'STUDIES INCLUDED: {n_inc + len(OTHER_METHODS)}  '
        f'(carried over {assessed.search1_id.notna().sum()} + other methods {len(OTHER_METHODS)} + new {len(new)})',
    ]
    prisma = BASE / 'results' / 'prisma_search2.txt'
    text = prisma.read_text(encoding='utf-8').split('\nPRISMA 2020 — Search 2 (full-text stage)')[0].rstrip('\n')
    prisma.write_text(text + '\n' + '\n'.join(lines) + '\n', encoding='utf-8')
    print('\n'.join(lines))
    added = [id_map[r] for r in new.rid if r not in prior_ids]
    print(f'Data Extraction: {len(new)} Search 2 rows (P57–P{int(new.pid_num.max())}); '
          f'newly numbered: {added or "none"}; backup at {backup.name}')


if __name__ == '__main__':
    main()
