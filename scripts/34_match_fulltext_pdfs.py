"""
Search 2 — match downloaded full-text PDFs to included records and report what is still missing.

Every PDF in corpus/pdfs that is not already named P##_ / S2_####_ is identified from the text of its
first two pages (via `pdftotext`): DOI match first, then the record title as a squashed substring
(letters/digits only, so line breaks and hyphenation don't matter). Confident matches are renamed to
S2_####_YEAR_Title.pdf; every rename is logged so it can be undone.

Outputs:
  corpus/search2_pdf_rename_log.csv       original name -> new name, match method
  corpus/search2_fulltext_checklist.xlsx  refreshed: status per included record
"""

import sys, re, subprocess
from pathlib import Path
import pandas as pd

sys.stdout.reconfigure(encoding='utf-8')

BASE = Path(Path(__file__).resolve().parent.parent)
PDFS = BASE / 'corpus' / 'pdfs'
INC  = BASE / 'corpus' / 'search2_included.csv'
LOG  = BASE / 'corpus' / 'search2_pdf_rename_log.csv'
CHK  = BASE / 'corpus' / 'search2_fulltext_checklist.xlsx'


def squash(t):
    return re.sub(r'[^a-z0-9]', '', str(t).lower())


def first_pages(pdf):
    r = subprocess.run(['pdftotext', '-l', '2', str(pdf), '-'], capture_output=True)
    return r.stdout.decode('utf-8', 'ignore')


def safe_name(rid, year, title):
    return f'{rid}_{year}_' + re.sub(r'[^\w\s-]', '', str(title))[:80].strip() + '.pdf'


def main():
    inc = pd.read_csv(INC)
    inc['t_sq'] = inc.title.map(squash)
    inc['doi_l'] = inc.doi.fillna('').str.lower()

    log = []
    for pdf in sorted(PDFS.glob('*')):
        if pdf.suffix.lower() != '.pdf' or re.match(r'^(P\d{2}|S2_\d{4})_', pdf.name):
            continue
        text = first_pages(pdf)
        tl, sq = text.lower(), squash(text)
        hit, how = None, ''
        for r in inc.itertuples():
            if r.doi_l and r.doi_l in tl:
                hit, how = r, 'doi'
                break
        if hit is None:
            for r in inc.itertuples():
                if len(r.t_sq) >= 25 and r.t_sq[:60] in sq:
                    hit, how = r, 'title'
                    break
        if hit is None:
            log.append((pdf.name, '', '', 'UNMATCHED' if text.strip() else 'UNMATCHED (no text layer)'))
            continue
        if list(PDFS.glob(f'{hit.rid}_*.pdf')):
            log.append((pdf.name, hit.rid, '', f'duplicate of existing {hit.rid} file ({how})'))
            continue
        new = safe_name(hit.rid, hit.year, hit.title)
        pdf.rename(PDFS / new)
        log.append((pdf.name, hit.rid, new, f'renamed ({how})'))

    lg = pd.DataFrame(log, columns=['original', 'rid', 'new_name', 'result'])
    if LOG.exists():
        lg = pd.concat([pd.read_csv(LOG), lg], ignore_index=True)
    lg.to_csv(LOG, index=False, encoding='utf-8-sig')

    # refresh checklist
    have_s2 = {'_'.join(p.name.split('_')[:2]) for p in PDFS.glob('S2_*.pdf')}
    have_p = {p.name[:3] for p in PDFS.glob('P*.pdf')}

    def status(r):
        if isinstance(r.search1_id, str) and r.search1_id in have_p:
            return '0 have PDF (Search 1)'
        if r.rid in have_s2:
            return '0 have PDF'
        return '1 MISSING - open access' if r.fulltext_status == 'open access - download' else '1 MISSING - library'

    inc['status'] = inc.apply(status, axis=1)
    inc['link'] = inc.doi.map(lambda d: f'https://doi.org/{d}' if isinstance(d, str) else '')
    inc.sort_values(['status', 'rid'])[['status', 'rid', 'search1_id', 'year', 'title', 'source', 'link']] \
        .to_excel(CHK, index=False)

    this_run = lg.tail(len(log))
    print('This run:', this_run.result.str.split(' ').str[0].value_counts().to_dict())
    print(inc.status.value_counts().sort_index().to_string())


if __name__ == '__main__':
    main()
