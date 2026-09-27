"""
Search 2 — OpenAlex retrieval (replaces Web of Science, which DLSU does not subscribe to).

Runs the harmonised payment × resistance search string against the OpenAlex API
(title + abstract), 2016–2026, English, journal articles, NO open-access filter.

Outputs:
  corpus/raw/search2_openalex.csv        one row per work (abstract reconstructed)
  corpus/raw/search2_openalex_query.json search date, exact filter string, record count
"""

import sys, json, csv, time, urllib.request, urllib.parse
from datetime import date
from pathlib import Path

sys.stdout.reconfigure(encoding='utf-8')

BASE = Path(Path(__file__).resolve().parent.parent)
RAW  = BASE / 'corpus' / 'raw'
OUT_CSV  = RAW / 'search2_openalex.csv'
OUT_JSON = RAW / 'search2_openalex_query.json'

# ── search string (keep identical in wording to the Scopus string in methodology) ──
PAYMENT = ('("digital payment" OR "digital payments" OR "mobile payment" OR "mobile payments" '
           'OR "cashless payment" OR "cashless payments" OR "contactless payment" OR "contactless payments" '
           'OR "electronic payment" OR "electronic payments" OR "e-payment" OR "e-payments" '
           'OR "mobile wallet" OR "mobile wallets" OR "digital wallet" OR "digital wallets" '
           'OR "e-wallet" OR "e-wallets" OR "QR payment" OR "QR code payment" OR "NFC payment" '
           'OR "facial recognition payment")')
RESIST  = ('(resistance OR "non-adoption" OR nonadoption OR reluctance OR reluctant OR rejection '
           'OR inhibitor OR inhibitors OR barrier OR barriers OR obstacle OR obstacles OR avoidance '
           'OR distrust OR discontinuance OR discontinue OR "switching intention" OR inertia OR "status quo")')
FILTER  = (f'title_and_abstract.search:{PAYMENT} AND {RESIST},'
           'publication_year:2016-2026,language:en,type:article')

API = 'https://api.openalex.org/works'


def get(params):
    url = API + '?' + urllib.parse.urlencode(params)
    for attempt in range(5):
        try:
            with urllib.request.urlopen(url, timeout=60) as r:
                return json.load(r)
        except Exception as e:
            print(f'  retry {attempt + 1}: {e}')
            time.sleep(2 * (attempt + 1))
    raise RuntimeError(f'OpenAlex request failed: {url}')


def abstract(inv):
    """OpenAlex stores abstracts as an inverted index {word: [positions]}."""
    if not inv:
        return ''
    pos = {p: w for w, ps in inv.items() for p in ps}
    return ' '.join(pos[i] for i in sorted(pos))


def row(w):
    loc = w.get('primary_location') or {}
    src = loc.get('source') or {}
    return {
        'openalex_id': w.get('id', '').rsplit('/', 1)[-1],
        'doi':         (w.get('doi') or '').replace('https://doi.org/', ''),
        'title':       (w.get('title') or '').strip(),
        'year':        w.get('publication_year'),
        'source':      src.get('display_name', ''),
        'publisher':   src.get('host_organization_name', ''),
        'authors':     '; '.join(a['author']['display_name'] for a in w.get('authorships', [])),
        'abstract':    abstract(w.get('abstract_inverted_index')),
        'keywords':    '; '.join(k['display_name'] for k in w.get('keywords', [])),
        'is_oa':       (w.get('open_access') or {}).get('is_oa'),
        'oa_url':      (w.get('open_access') or {}).get('oa_url') or '',
        'cited_by':    w.get('cited_by_count'),
        'type':        w.get('type'),
        'language':    w.get('language'),
    }


def main():
    rows, cursor, total = [], '*', None
    while cursor:
        d = get({'filter': FILTER, 'per-page': 200, 'cursor': cursor})
        total = d['meta']['count']
        rows += [row(w) for w in d['results']]
        cursor = d['meta'].get('next_cursor') if d['results'] else None
        print(f'  fetched {len(rows)}/{total}')

    with open(OUT_CSV, 'w', newline='', encoding='utf-8-sig') as f:
        wr = csv.DictWriter(f, fieldnames=list(rows[0].keys()))
        wr.writeheader()
        wr.writerows(rows)

    meta = {
        'database': 'OpenAlex (api.openalex.org)',
        'search_date': date.today().isoformat(),
        'filter': FILTER,
        'reported_count': total,
        'retrieved': len(rows),
        'with_abstract': sum(bool(r['abstract']) for r in rows),
        'open_access': sum(bool(r['is_oa']) for r in rows),
    }
    OUT_JSON.write_text(json.dumps(meta, indent=2), encoding='utf-8')
    print(json.dumps(meta, indent=2))


if __name__ == '__main__':
    main()
