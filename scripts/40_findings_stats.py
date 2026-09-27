"""
Section 4 (Search 2) — descriptive statistics for the Findings, computed from the final 98-paper corpus.

Every number reported in manuscript/findings.txt should be traceable to this script's output.

Inputs:
  corpus/eligibility_review.xlsx          Data Extraction (Search 2 status = included)
  results/search2/bertopic_doc_topics.csv sentence-level topic + theme (38_themes_search2.py)
  results/search2/mapfile.txt             VOSviewer map (clusters)

Outputs:
  results/search2/findings_stats.txt   human-readable report
  results/search2/paper_profile.csv    one row per paper: normalised theory families, form of resistance,
                                       primary BERTopic theme
"""

import sys, re
from collections import Counter
from pathlib import Path
import pandas as pd

sys.stdout.reconfigure(encoding='utf-8')

BASE = Path(Path(__file__).resolve().parent.parent)
OUT  = BASE / 'results' / 'search2'
METHOD_THEME = 'Methodological / generic (not synthesised)'

THEORY = {   # family -> regex on the Theory Framework field
    'IRT': r'\bIRT\b|innovation resistance|barrier-breaker|functional/(?:social-)?psychological',
    'TAM': r'\bTAM\b|technology acceptance',
    'UTAUT': r'UTAUT',
    'DOI': r'\bDOI\b|IDT|diffusion',
    'Status quo bias / inertia': r'status quo|inertia|SQB',
    'Push-pull-mooring': r'\bPPM\b|push.?pull',
    'Privacy / threat theories': r'\bPMT\b|APCO|privacy calculus|TTAT|threat|information boundary',
    'Dual-factor / reasoning / valence': r'dual factor|\bBRT\b|valence|behavio(?:u)?ral reasoning',
    'Continuance (ECM / IS success)': r'\bECM\b|continuance|expectation.?confirmation|IS success',
    'Value-based (VAM)': r'\bVAM\b|value-based',
    'Technology readiness': r'readiness|\bTRI\b',
    'No named theory': r'no named|N/A|no behavioral|^factor analysis|cluster analysis|general barriers',
}
ADOPTION_THEORIES = {'TAM', 'UTAUT', 'DOI', 'Value-based (VAM)', 'Technology readiness'}

FORMS = {   # Resistance Type vocabulary -> form of resistance (Section 2.3)
    'Non-adoption / pre-adoption resistance': 'Pre-adoption', 'Postponement': 'Pre-adoption',
    'Resistance to full adoption': 'Partial', 'Inertia / status quo': 'Pre-adoption',   # staying with cash
    'Discontinuance / post-adoption resistance': 'Post-adoption',
    'Exclusion / involuntary non-adoption': 'Pre-adoption',
}

# variant driver labels (mostly from Search 1 manual coding) -> controlled vocabulary
DRIVER_ALIAS = {
    'Service failure': 'Service/system quality failure', 'Financial risk': 'Perceived risk',
    'Operational risk': 'Perceived risk', 'Perceived complexity (usage barrier)': 'Usage barrier/complexity',
    'Tradition/cash habit (moderator)': 'Tradition/cash habit', 'Access barrier': 'Financial exclusion/access barrier',
    'Other: sunk costs': 'Inertia/switching cost', 'Other: loss aversion': 'Inertia/switching cost',
    'Other: institutional inertia': 'Inertia/switching cost',
    'Other: technostress': 'Technology anxiety', 'Other: technostress (active innovation resistance)': 'Technology anxiety',
    'Other: perceived threat': 'Perceived risk', 'Other: perceived COVID-19 risk': 'Perceived risk',
    'Other: lack of awareness': 'Lack of awareness', 'Other: embarrassment': 'Image barrier',
    'Other: limited vendor acceptance': 'Infrastructure barrier', 'Other: incompatibility abroad': 'Infrastructure barrier',
    'Other: poor customer support': 'Service/system quality failure',
    'Other: flexibility/freedom of cash': 'Tradition/cash habit',
}

COUNTRY_FIX = {'USA': 'United States', 'UK': 'United Kingdom', 'Brunei Darussalam': 'Brunei',
               'Brunei (inferred)': 'Brunei', 'India (Ladakh)': 'India', 'India (semi-urban)': 'India',
               'Indonesia (Aceh)': 'Indonesia', 'China (mainland tourists)': 'China'}
REGION = {
    'Asia': ['India', 'China', 'Malaysia', 'Indonesia', 'Taiwan', 'Pakistan', 'Vietnam', 'South Korea', 'Brunei',
             'Thailand', 'Japan', 'Bangladesh', 'Philippines', 'Singapore', 'Hong Kong'],
    'Middle East': ['Oman', 'Saudi Arabia', 'Turkey', 'Jordan', 'Kuwait', 'Egypt', 'United Arab Emirates'],
    'Europe': ['Sweden', 'Italy', 'United Kingdom', 'Poland', 'Austria', 'Germany', 'Switzerland', 'Finland',
               'Russia', 'Spain', 'Portugal'],
    'Africa': ['Tanzania', 'Nigeria', 'South Africa', 'Ghana', 'Kenya'],
    'Americas': ['United States', 'Haiti', 'Peru', 'Brazil', 'Mexico'],
    'Oceania': ['Australia', 'New Zealand'],
}


def split(v):
    return [t.strip() for t in re.split(r';', str(v)) if t.strip() and t.strip().lower() != 'nan']


def countries(v):
    out = set()
    for part in re.split(r'[;,/]| and ', str(v)):
        p = part.strip().strip('()')
        p = COUNTRY_FIX.get(p, re.sub(r'\s*\(.*$', '', p))
        if any(p in c for c in REGION.values()):
            out.add(p)
    return out


def method_group(v):
    v = str(v)
    if 'Mixed' in v:
        return 'Mixed methods'
    if 'Qualitative' in v:
        return 'Qualitative'
    if 'Conceptual' in v:
        return 'Conceptual'
    if 'MCDM' in v or 'Expert' in v:
        return 'MCDM / expert-based'
    if 'NLP' in v or 'Computational' in v:
        return 'Computational / NLP'
    return 'Survey-based quantitative'


def main():
    d = pd.read_excel(BASE / 'corpus' / 'eligibility_review.xlsx', sheet_name='Data Extraction')
    d = d[d['Search 2 status'].astype(str).str.startswith('included')].copy()
    d['num'] = d.ID.str[1:].astype(int)
    d = d.sort_values('num')
    n = len(d)
    lines = [f'Corpus: {n} papers', '']

    def pct(k):
        return f'{k} ({100 * k / n:.0f}%)'

    def ids(mask):
        return ', '.join(d.loc[mask, 'ID'])

    # years
    yr = d.Year.value_counts().sort_index()
    lines += ['YEARS', str(yr.to_dict()),
              f'2020 onward: {pct((d.Year >= 2020).sum())}; 2024 onward: {pct((d.Year >= 2024).sum())}', '']

    # countries / regions
    d['countries'] = d['Country Context'].map(countries)
    cc = Counter(c for s in d.countries for c in s)
    reg = Counter(r for s in d.countries for r in {k for k, v in REGION.items() if s & set(v)})
    lines += ['COUNTRIES', f'distinct countries: {len(cc)}', str(dict(cc.most_common())),
              f'papers with no single identifiable country: {(d.countries.map(len) == 0).sum()} '
              f'({ids(d.countries.map(len) == 0)})', 'REGIONS (papers)', str(dict(reg.most_common())), '']

    # methods
    d['method_group'] = d.Method.map(method_group)
    lines += ['METHODS', str({k: pct(v) for k, v in d.method_group.value_counts().items()}), '']

    # theories
    for fam, rx in THEORY.items():
        d[fam] = d['Theory Framework'].astype(str).str.contains(rx, case=False, regex=True)
    lines += ['THEORY FAMILIES (papers)']
    for fam in THEORY:
        lines.append(f'  {fam}: {pct(d[fam].sum())}  [{ids(d[fam])}]')
    irt_adopt = d.IRT & d[list(ADOPTION_THEORIES)].any(axis=1)
    lines += [f'IRT combined with an adoption theory: {irt_adopt.sum()} of {d.IRT.sum()} IRT papers [{ids(irt_adopt)}]',
              f'IRT combined with status quo bias / PPM: '
              f'{(d.IRT & (d["Status quo bias / inertia"] | d["Push-pull-mooring"])).sum()}', '']

    # payment types
    pt = Counter(t for v in d['Payment Type'] for t in split(v))
    lines += ['PAYMENT TYPES (papers)', str(dict(pt.most_common())), '']

    # forms of resistance
    d['forms'] = d['Resistance Type'].map(lambda v: {FORMS[t] for t in split(v) if t in FORMS})
    d['barrier_only'] = d.forms.map(len) == 0
    fc = Counter(f for s in d.forms for f in s)
    lines += ['FORMS OF RESISTANCE (papers; a paper can have more than one)']
    for f in ['Pre-adoption', 'Partial', 'Post-adoption']:
        m = d.forms.map(lambda s: f in s)
        lines.append(f'  {f}: {pct(m.sum())}  [{ids(m)}]')
    lines.append(f'  Barrier-based only (form unspecified): {pct(d.barrier_only.sum())}  [{ids(d.barrier_only)}]')
    for f in ['Pre-adoption', 'Partial', 'Post-adoption']:
        m = d.forms.map(lambda s: f in s)
        lines.append(f'  {f} by period: 2016-2021 {(m & (d.Year <= 2021)).sum()}, 2022-2023 '
                     f'{(m & d.Year.between(2022, 2023)).sum()}, 2024-2026 {(m & (d.Year >= 2024)).sum()}')
    lines.append('')

    # drivers (variant labels merged; each driver counted once per paper)
    d['drivers'] = d['Resistance Drivers'].map(lambda v: {DRIVER_ALIAS.get(t, t) for t in split(v)})
    dc = Counter(t for s in d.drivers for t in s)
    lines += ['RESISTANCE DRIVERS (papers)']
    for drv, k in dc.most_common():
        if k >= 2:
            lines.append(f'  {drv}: {pct(k)}  [{ids(d.drivers.map(lambda s: drv in s))}]')
    lines.append(f'  single-paper drivers: ' + '; '.join(f'{k} [{ids(d.drivers.map(lambda s: k in s))}]'
                                                       for k, v in dc.items() if v == 1))
    irt5 = ['Usage barrier/complexity', 'Value barrier', 'Perceived risk', 'Tradition/cash habit', 'Image barrier']
    outside = d.drivers.map(lambda s: bool(s - set(irt5)))
    lines += [f'Papers reporting at least one driver outside the five IRT barriers: {pct(outside.sum())}', '']

    # BERTopic: primary theme per paper (majority of content sentences)
    docs = pd.read_csv(OUT / 'bertopic_doc_topics.csv')
    content = docs[~docs.Theme.isin(['Outlier', METHOD_THEME])]
    prim = content.groupby('Paper_ID').Theme.agg(lambda s: s.value_counts().index[0])
    d['primary_theme'] = d.ID.map(prim).fillna('(no content sentences)')
    lines += ['BERTOPIC PRIMARY THEME (papers)']
    for th, k in d.primary_theme.value_counts().items():
        lines.append(f'  {th}: {k}  [{ids(d.primary_theme == th)}]')
    touch = content.groupby('Theme').Paper_ID.nunique().sort_values(ascending=False)
    lines += ['BERTOPIC PAPERS WITH >=1 SENTENCE PER THEME', str(touch.to_dict()), '']

    # framing check: IRT papers vs adoption-model framing theme
    fr = 'Adoption-model framing (TAM/UTAUT/value)'
    has_fr = d.ID.isin(content[content.Theme == fr].Paper_ID)
    lines += ['FRAMING CHECK',
              f'IRT papers: {d.IRT.sum()} | primary theme IRT: {(d.IRT & (d.primary_theme == "IRT framework & barrier typology")).sum()}'
              f' | primary theme adoption-model framing: {(d.IRT & (d.primary_theme == fr)).sum()}'
              f' | any adoption-model framing sentence: {(d.IRT & has_fr).sum()}',
              f'IRT papers by primary theme: {d[d.IRT].primary_theme.value_counts().to_dict()}',
              f'All papers with any adoption-model framing sentence: {pct(has_fr.sum())}',
              f'Papers using an adoption theory (TAM/UTAUT/DOI/VAM/TRI): {pct(d[list(ADOPTION_THEORIES)].any(axis=1).sum())}',
              '']

    # VOSviewer clusters
    m = pd.read_csv(OUT / 'mapfile.txt', sep='\t', encoding='utf-8-sig')
    m.columns = ['id', 'label', 'x', 'y', 'cluster', 'links', 'tls', 'occ', 'year']
    lines += ['VOSVIEWER', f'keywords on map: {len(m)}, clusters: {m.cluster.nunique()}']
    for c, g in m.sort_values('occ', ascending=False).groupby('cluster'):
        lines.append(f'  C{c}: n={len(g)} occ={g.occ.sum()} avg_year={g.year.mean():.1f} :: '
                     + '; '.join(f'{r.label}({r.occ})' for r in g.itertuples()))
    lines.append('  resistance vocabulary: ' + '; '.join(
        f'{k}=C{int(m[m.label == k].cluster.iloc[0])}' for k in
        ['resistance', 'barrier', 'inhibitor', 'innovation resistance theory', 'non-adoption intention',
         'inertia', 'status quo bias', 'discontinuance intention'] if (m.label == k).any()))

    report = '\n'.join(lines)
    (OUT / 'findings_stats.txt').write_text(report, encoding='utf-8')
    prof = d[['ID', 'Year', 'method_group', 'primary_theme'] + list(THEORY)].copy()
    prof['forms'] = d.forms.map(lambda s: '; '.join(sorted(s)) or 'Barrier-based only')
    prof['countries'] = d.countries.map(lambda s: '; '.join(sorted(s)))
    prof.to_csv(OUT / 'paper_profile.csv', index=False, encoding='utf-8-sig')
    print(report)


if __name__ == '__main__':
    main()
