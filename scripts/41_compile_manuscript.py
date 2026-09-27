"""
Compile the Financial Innovation manuscript (replaces 25_finalize_manuscript.py for the Search 2 version).

1. Reads the seven section files (text after a line starting '---' is treated as notes and dropped).
2. Resolves every [PXX] / [REF_X] citation tag to Springer author-year style:
     narrative   'Laukkanen [REF_LAUKKANEN]'  ->  'Laukkanen (2016)'
     parenthetical '[P01, REF_DAVIS]'        ->  '(Talwar et al. 2021; Davis 1989)'
   Same author(s) and year get a/b suffixes (e.g. Dimitrova 2024a, 2024b).
3. Builds an alphabetical reference list. Bibliographic data come from Crossref by DOI (cached), so
   authors, volume, issue and pages are the publisher's; every Crossref title is compared with our own
   title to catch wrong DOIs. References without a Crossref DOI are written by hand in MANUAL_REFS.

Inputs:
  manuscript/{abstract,introduction,background,methodology,findings,discussion,conclusion}.txt
  corpus/eligibility_review.xlsx (Data Extraction) ; corpus/search2_merged.csv (DOI fallback)

Outputs:
  manuscript/manuscript_full.txt, manuscript/reference_list.txt
  results/search2/reference_check.csv   one row per reference: source, title similarity, flags
  results/search2/crossref_cache.json
"""

import sys, re, json, difflib, unicodedata, urllib.request, urllib.parse
from pathlib import Path
import pandas as pd

sys.stdout.reconfigure(encoding='utf-8')

BASE = Path(Path(__file__).resolve().parent.parent)
MS   = BASE / 'manuscript'
OUT  = BASE / 'results' / 'search2'
CACHE = OUT / 'crossref_cache.json'
SECTIONS = ['abstract', 'introduction', 'background', 'methodology', 'findings', 'discussion', 'conclusion']

# REF tags cited in the text. 'doi' entries are looked up in Crossref; 'manual' entries are used as written
# (DataCite/arXiv DOIs, books, reports). manual = (in-text authors, year, reference string without year).
REF_DOI = {
    'REF_DAVIS': '10.2307/249008', 'REF_VENKATESH': '10.2307/30036540',
    'REF_RAM_SHETH': '10.1108/EUM0000000002542', 'REF_LAUKKANEN': '10.1016/j.jbusres.2016.01.013',
    'REF_PRISMA': '10.1136/bmj.n71', 'REF_SBERT': '10.18653/v1/D19-1410',
    'REF_HDBSCAN': '10.1007/978-3-642-37456-2_14', 'REF_VOS': '10.1007/s11192-009-0146-3',
    'REF_SAMUELSON': '10.1007/BF00055564', 'REF_DINEV': '10.1287/isre.1060.0080',
    'REF_KLEIJNEN': '10.1016/j.joep.2009.02.004', 'REF_HEIDENREICH': '10.1111/jpim.12161',
    'REF_CENFETELLI': '10.17705/1jais.00059', 'REF_KIM_KANKANHALLI': '10.2307/20650309',
    'REF_ANGEL': '10.1186/s43093-025-00712-6',
    'REF_YU_FRP': '10.1002/cb.2385', 'REF_TANWAR': '10.1080/0361526X.2025.2608356',
    'REF_DASILVA': '10.1186/s40854-025-00855-z', 'REF_HA': '10.1186/s40854-024-00741-0',
    'REF_IDROS': '10.18517/ijaseit.16.3.21645',
}
MANUAL_REFS = {
    # Crossref holds an Inderscience pre-publication placeholder (vol 1, issue 1, 2022); details from Scopus
    'REF_CHAWLA': ('Chawla and Kumar', 2026, 'Chawla S, Kumar S (2026) Barriers in the adoption of digital payment '
                   'services: a systematic literature review. International Journal of Business Information Systems '
                   '51(4):478-502. https://doi.org/10.1504/IJBIS.2022.10050075'),
    'REF_WORLDPAY_2025': ('Worldpay', 2025, 'Worldpay (2025) Global payments report 2025 (10th anniversary edition). '
                          'Worldpay. https://worldpay.com/en/insights/articles/gpr-2025-released'),
    'REF_ROGERS': ('Rogers', 2003, 'Rogers EM (2003) Diffusion of innovations, 5th edn. Free Press, New York'),
    'REF_BERTOPIC': ('Grootendorst', 2022, 'Grootendorst M (2022) BERTopic: neural topic modeling with a class-based '
                     'TF-IDF procedure. arXiv:2203.05794. https://doi.org/10.48550/arXiv.2203.05794'),
    'REF_UMAP': ('McInnes et al.', 2018, 'McInnes L, Healy J, Melville J (2018) UMAP: uniform manifold approximation '
                 'and projection for dimension reduction. arXiv:1802.03426. https://doi.org/10.48550/arXiv.1802.03426'),
    'REF_OPENALEX': ('Priem et al.', 2022, 'Priem J, Piwowar H, Orr R (2022) OpenAlex: a fully-open index of scholarly '
                     'works, authors, venues, institutions, and concepts. arXiv:2205.01833. '
                     'https://doi.org/10.48550/arXiv.2205.01833'),
}


# Corpus papers whose Crossref record is wrong or unusable; written from the article PDF.
MANUAL_P = {
    # the DOI printed on the article resolves in Crossref to a different JTAER article (registration error)
    'P74': ('Fan et al.', 2021, 'Fan L, Zhang X, Rai L, Du Y (2021) Mobile payment: the next frontier of payment '
            'systems? An empirical study based on push-pull-mooring framework. Journal of Theoretical and Applied '
            'Electronic Commerce Research 16(2):155-169. https://doi.org/10.4067/S0718-18762021000200111'),
    # Crossref has no author list
    'P100': ('Pinchot et al.', 2016, 'Pinchot JL, Mishra S, Paullet KL, Kohun FG (2016) Exploring barriers to adoption '
             'of mobile payments for university students: lack of awareness, lack of availability, and perceived '
             'security risks. Issues in Information Systems 17(3):20-30. https://doi.org/10.48009/3_iis_2016_20-30'),
}


def strip_accents(s):
    return ''.join(c for c in unicodedata.normalize('NFKD', s) if not unicodedata.combining(c))


def norm(s):
    return re.sub(r'\s+', ' ', re.sub(r'[^a-z0-9 ]', ' ', strip_accents(str(s)).lower())).strip()


def crossref(doi, cache):
    key = doi.lower()
    if key not in cache:
        url = 'https://api.crossref.org/works/' + urllib.parse.quote(doi)
        try:
            with urllib.request.urlopen(urllib.request.Request(url, headers={'User-Agent': 'review-compile/1.0'}),
                                        timeout=30) as r:
                cache[key] = json.load(r)['message']
        except Exception as e:
            cache[key] = {'_error': str(e)}
    return cache[key]


def initials(given):
    parts = re.split(r'[\s\-.]+', strip_accents(given or ''))
    return ''.join(p[0].upper() for p in parts if p)


FAMILY_FIX = {'AI-Tabbaa': 'Al-Tabbaa'}   # Crossref typo (capital I for lower-case l)


def fix_family(f):
    f = FAMILY_FIX.get(f, f)
    return f.title() if f.isupper() and len(f) > 3 else f   # 'MEHER' -> 'Meher'


def from_crossref(m):
    """-> dict(families, intext_authors, year, ref_without_year, title) in Springer basic style."""
    authors = m.get('author') or []
    if any(a.get('family') for a in authors):          # drop organisation entries listed as authors
        authors = [a for a in authors if a.get('family')]
    fams = [fix_family(a.get('family') or a.get('name', '')) for a in authors]
    names = [f"{f} {initials(a.get('given'))}".strip() for f, a in zip(fams, authors)]
    # year of the journal issue where known, otherwise first publication (online-first)
    year = (m.get('published-print') or m.get('issued') or m.get('published') or {}).get('date-parts', [[None]])[0][0]
    title = re.sub(r'<[^>]+>', '', (m.get('title') or [''])[0]).strip()
    cont = (m.get('container-title') or [''])[0]
    vol, iss = m.get('volume', ''), m.get('issue', '')
    pages = m.get('page') or m.get('article-number') or ''
    loc = f' {vol}' if vol else ''
    loc += f'({iss})' if iss and vol else ''
    loc += f':{pages}' if pages and vol else (f' {pages}' if pages else '')
    kind = m.get('type', '')
    if kind == 'book-chapter':
        body = f'{title}. In: {cont}. {m.get("publisher", "")}, pp {pages}' if pages else f'{title}. In: {cont}'
    elif kind == 'proceedings-article':
        body = f'{title}. In: {cont}{", pp " + pages if pages else ""}'
    else:
        body = f'{title}. {cont}{loc}'
    return {'families': fams, 'names': names, 'year': year, 'title': title, 'body': body,
            'doi': m.get('DOI', '')}


def intext_authors(fams):
    fams = [f for f in fams if f]
    if not fams:
        return 'Anonymous'
    if len(fams) == 1:
        return fams[0]
    if len(fams) == 2:
        return f'{fams[0]} and {fams[1]}'
    return f'{fams[0]} et al.'


def main():
    cache = json.loads(CACHE.read_text(encoding='utf-8')) if CACHE.exists() else {}

    # ── sections ──
    texts = []
    for s in SECTIONS:
        t = (MS / f'{s}.txt').read_text(encoding='utf-8')
        t = re.split(r'\n---', t)[0].strip()
        texts.append(t)
    # title from the title page (single source), as the first line of the manuscript
    tp = (MS / 'title_page.txt').read_text(encoding='utf-8').split('\n')
    title = tp[tp.index('TITLE') + 1].strip()
    texts.insert(0, f'TITLE: {title}')
    full = '\n\n'.join(texts)
    tags = list(dict.fromkeys(re.findall(r'\b(P\d+|REF_[A-Z0-9_]+)\b', full)))

    # ── metadata for P tags ──
    ex = pd.read_excel(BASE / 'corpus' / 'eligibility_review.xlsx', sheet_name='Data Extraction').set_index('ID')
    merged = pd.read_csv(BASE / 'corpus' / 'search2_merged.csv')
    doi_by_title = {norm(t): d for t, d in zip(merged.title, merged.doi) if isinstance(d, str)}

    refs, checks = {}, []
    for tag in tags:
        if tag in MANUAL_REFS or tag in MANUAL_P:
            a, y, s = MANUAL_REFS.get(tag) or MANUAL_P[tag]
            refs[tag] = {'intext': a, 'year': y, 'full': s, 'sortkey': norm(a) + str(y)}
            checks.append({'tag': tag, 'source': 'manual', 'similarity': '', 'flag': ''})
            continue
        if tag.startswith('REF_'):
            doi, our_title = REF_DOI.get(tag), None
        else:
            row = ex.loc[tag]
            our_title = str(row.Title)
            doi = str(row.DOI).strip() if isinstance(row.DOI, str) and row.DOI.strip() else doi_by_title.get(norm(our_title))
        if not doi:
            checks.append({'tag': tag, 'source': 'missing', 'similarity': '', 'flag': 'NO DOI'})
            refs[tag] = {'intext': tag, 'year': '', 'full': f'[{tag}: reference not found]', 'sortkey': 'zzz'}
            continue
        doi = re.sub(r'^https?://(dx\.)?doi\.org/', '', doi)
        m = crossref(doi, cache)
        if '_error' in m:
            checks.append({'tag': tag, 'doi': doi, 'source': 'crossref failed', 'similarity': '', 'flag': m['_error']})
            refs[tag] = {'intext': tag, 'year': '', 'full': f'[{tag}: Crossref lookup failed for {doi}]', 'sortkey': 'zzz'}
            continue
        c = from_crossref(m)
        if not c['families'] and tag.startswith('P') and isinstance(ex.loc[tag].Authors, str):
            # Crossref lacks authors: use the extraction sheet ('Surname I.N.; ...')
            auth = [a.strip() for a in ex.loc[tag].Authors.split(';') if a.strip()]
            c['families'] = [a.rsplit(' ', 1)[0] for a in auth]
            c['names'] = [a.replace('.', '') for a in auth]
        if our_title:   # ignore translated titles appended after '; ['
            our_title = our_title.split('; [')[0]
        sim = difflib.SequenceMatcher(None, norm(our_title), norm(c['title'])).ratio() if our_title else None
        flag = 'TITLE MISMATCH' if sim is not None and sim < 0.85 else ''
        if not c['families'] or not c['year']:
            flag = (flag + ' INCOMPLETE').strip()
        checks.append({'tag': tag, 'doi': doi, 'source': 'crossref', 'similarity': '' if sim is None else round(sim, 2),
                       'flag': flag, 'our_title': our_title or '', 'crossref_title': c['title']})
        refs[tag] = {'intext': intext_authors(c['families']), 'year': c['year'],
                     'names': ', '.join(c['names']), 'body': c['body'], 'doi': c['doi'],
                     'sortkey': norm(' '.join(c['families'])) + str(c['year'])}
    CACHE.write_text(json.dumps(cache, ensure_ascii=False, indent=1), encoding='utf-8')

    # ── a/b suffixes for identical author-year labels ──
    groups = {}
    for tag, r in refs.items():
        groups.setdefault((r['intext'], r['year']), []).append(tag)
    for (a, y), ts in groups.items():
        ts.sort(key=lambda t: norm(refs[t].get('body') or refs[t].get('full', '')))
        for i, t in enumerate(ts):
            refs[t]['ylabel'] = f'{y}{"abcdefgh"[i]}' if len(ts) > 1 else str(y)
    for r in refs.values():
        if 'body' in r:
            r['full'] = f"{r['names']} ({r['ylabel']}) {r['body']}. https://doi.org/{r['doi']}"

    # ── replace citation brackets ──
    def repl(m):
        inner = m.group(1)
        found = re.findall(r'\b(P\d+|REF_[A-Z0-9_]+)\b', inner)
        if not found:
            return m.group(0)
        prefix = re.match(r'^\s*(e\.g\.,?|see|cf\.)\s*', inner)
        before = full_text[max(0, m.start() - 80):m.start()].rstrip()
        if len(found) == 1:
            r = refs[found[0]]
            if norm(before).endswith(norm(r['intext'])):
                return f'({r["ylabel"]})'
        # same authors cited together -> 'Sait et al. 2026a, b' / 'Dimitrova 2024, 2025'
        merged = {}
        for t in found:
            merged.setdefault(refs[t]['intext'], []).append(refs[t]['ylabel'])
        parts = []
        for a, ys in merged.items():
            ys = sorted(ys)
            yrs = [ys[0]] + [y[4:] if y[:4] == ys[0][:4] and len(y) > 4 and len(ys[0]) > 4 else y for y in ys[1:]]
            parts.append(f'{a} {", ".join(yrs)}')
        items = '; '.join(parts)
        return f'({prefix.group(1) + " " if prefix else ""}{items})'

    full_text = full
    compiled = re.sub(r'\s?\[([^\]]*\b(?:P\d+|REF_[A-Z0-9_]+)\b[^\]]*)\]',
                      lambda m: ' ' + repl(m), full_text)
    leftover = re.findall(r'\b(REF_[A-Z0-9_]+)\b|\[P\d+', compiled)
    assert not leftover, f'unresolved citation tags: {set(leftover)}'

    ref_text = 'REFERENCES\n\n' + '\n\n'.join(r['full'] for r in sorted(refs.values(), key=lambda r: (r['sortkey'], r.get('ylabel', ''))))
    disclosure = ('AI DISCLOSURE\n'
                  'During the preparation of this work the authors used Claude Code (Anthropic) to assist with '
                  'language editing and code development. The authors reviewed and edited all content and take '
                  'full responsibility for the content of the published article.')
    # declarations: identifying passages are marked <<ID>>...<</ID>> and removed from the blind version
    decl = re.split(r'\n---', (MS / 'declarations.txt').read_text(encoding='utf-8'))[0].strip()
    full_decl = re.sub(r'<</?ID>>', '', decl)
    blind_decl = re.sub(r'<<ID>>.*?<</ID>>', '[Removed for blind review]', decl, flags=re.S)
    for name, d in [('manuscript_full.txt', full_decl), ('manuscript_blind.txt', blind_decl)]:
        (MS / name).write_text(compiled + '\n\n' + d + '\n\n' + disclosure + '\n\n' + ref_text + '\n', encoding='utf-8')
    (MS / 'reference_list.txt').write_text(ref_text + '\n', encoding='utf-8')
    pd.DataFrame(checks).to_csv(OUT / 'reference_check.csv', index=False, encoding='utf-8-sig')
    pd.DataFrame([{'tag': t, 'citation': f'{r["intext"]} ({r["ylabel"]})'} for t, r in refs.items()]) \
        .to_csv(OUT / 'citation_labels.csv', index=False, encoding='utf-8-sig')   # used for Table 3

    ck = pd.DataFrame(checks)
    print(f'Citation tags: {len(tags)} ({sum(t.startswith("P") for t in tags)} corpus, '
          f'{sum(t.startswith("REF") for t in tags)} other) | references: {len(refs)}')
    print('Sources:', ck.source.value_counts().to_dict())
    bad = ck[ck.flag.astype(str).str.len() > 0]
    print(f'Flagged: {len(bad)}')
    if len(bad):
        print(bad.drop(columns=[c for c in ['our_title'] if c in bad]).to_string(index=False, max_colwidth=70))
    print('Words (text before references):', len(compiled.split()))


if __name__ == '__main__':
    main()
