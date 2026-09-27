"""
Search 2 — download open-access full texts for included records.

For each record in corpus/search2_included.csv with fulltext_status 'open access - download',
query OpenAlex (by DOI, else title) for every OA location's pdf_url, try each, and keep the first
response that is actually a PDF. Files are saved as corpus/pdfs/S2_####_YEAR_Title.pdf.

Output:
  corpus/pdfs/S2_*.pdf
  corpus/search2_oa_download_log.csv   rid, status, url tried / reason
"""

import sys, re, json, urllib.request, urllib.parse
from pathlib import Path
import pandas as pd

sys.stdout.reconfigure(encoding='utf-8')

BASE = Path(Path(__file__).resolve().parent.parent)
INC  = BASE / 'corpus' / 'search2_included.csv'
PDFS = BASE / 'corpus' / 'pdfs'
LOG  = BASE / 'corpus' / 'search2_oa_download_log.csv'
UA   = {'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64)'}


def get_json(url):
    with urllib.request.urlopen(urllib.request.Request(url, headers=UA), timeout=60) as r:
        return json.load(r)


def candidate_urls(row):
    if isinstance(row.doi, str) and row.doi:
        w = get_json('https://api.openalex.org/works/doi:' + urllib.parse.quote(row.doi.lower()))
    else:
        res = get_json('https://api.openalex.org/works?' + urllib.parse.urlencode(
            {'filter': f'title.search:{row.title[:200]}', 'per-page': 1}))['results']
        w = res[0] if res else {}
    locs = [w.get('best_oa_location') or {}] + (w.get('locations') or [])
    urls = [l.get('pdf_url') for l in locs if l.get('pdf_url')]
    urls += [l.get('landing_page_url') for l in locs if l.get('is_oa') and l.get('landing_page_url')]
    if isinstance(row.oa_url, str) and row.oa_url:
        urls.append(row.oa_url)
    return list(dict.fromkeys(urls))


def fetch_pdf(url):
    with urllib.request.urlopen(urllib.request.Request(url, headers=UA), timeout=90) as r:
        data = r.read()
    return data if data[:5] == b'%PDF-' else None


def filename(row):
    title = re.sub(r'[^\w\s-]', '', str(row.title))[:80].strip()
    return f'{row.rid}_{row.year}_{title}.pdf'


def main():
    inc = pd.read_csv(INC)
    todo = inc[inc.fulltext_status == 'open access - download']
    log = []
    for row in todo.itertuples():
        if list(PDFS.glob(f'{row.rid}_*.pdf')):
            log.append((row.rid, 'already on file', ''))
            continue
        status, note = 'failed', 'no candidate URL'
        try:
            urls = candidate_urls(row)
        except Exception as e:
            urls, note = [], f'OpenAlex lookup error: {e}'
        for u in urls:
            try:
                data = fetch_pdf(u)
            except Exception as e:
                note = f'{type(e).__name__} at {u}'
                continue
            if data:
                (PDFS / filename(row)).write_bytes(data)
                status, note = 'downloaded', u
                break
            note = f'not a PDF at {u}'
        log.append((row.rid, status, note))
        print(f'{row.rid}: {status}')
    pd.DataFrame(log, columns=['rid', 'status', 'detail']).to_csv(LOG, index=False, encoding='utf-8-sig')
    print(pd.Series([s for _, s, _ in log]).value_counts().to_dict())


if __name__ == '__main__':
    main()
