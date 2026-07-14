"""
Finalize manuscript:
1. Read all 6 section files (strip notes after ---)
2. Extract all citation tags PXX and REF_X in order of first appearance
   (handles comma-separated groups like [P01, P02, P03])
3. Build full reference list from eligibility sheet + pre-written REF_X entries
4. Replace all tags with numbered citations [1], [2] ...
5. Write manuscript_full.txt and reference_list.txt
6. Write table1_final.csv and table2_themes.csv
"""
import re, sys, pandas as pd
from pathlib import Path

sys.stdout.reconfigure(encoding='utf-8')

BASE = Path(r"D:\Research & Publications\review_DigPay-techResistance")

# ── Pre-written REF_X citation strings ──────────────────────────────────────
REF_STRINGS = {
    'REF_WORLDPAY_2025': 'Worldpay. Global Payments Report 2025 (10th Anniversary Edition). Worldpay; 2025. Available from: https://worldpay.com/en/insights/articles/gpr-2025-released',
    'REF_DAVIS':         'Davis FD. Perceived usefulness, perceived ease of use, and user acceptance of information technology. MIS Q. 1989;13(3):319-340. https://doi.org/10.2307/249008',
    'REF_VENKATESH':     'Venkatesh V, Morris MG, Davis GB, Davis FD. User acceptance of information technology: toward a unified view. MIS Q. 2003;27(3):425-478. https://doi.org/10.2307/30036540',
    'REF_RAM_SHETH':     'Ram S, Sheth JN. Consumer resistance to innovations: the marketing problem and its solutions. J Consum Mark. 1989;6(2):5-14. https://doi.org/10.1108/EUM0000000002542',
    'REF_LAUKKANEN':     'Laukkanen T. Consumer adoption versus rejection decisions in seemingly similar service innovations: the case of the Internet and mobile banking. J Bus Res. 2016;69(7):2432-2439. https://doi.org/10.1016/j.jbusres.2016.01.013',
    'REF_PRISMA':        'Page MJ, McKenzie JE, Bossuyt PM, Boutron I, Hoffmann TC, Mulrow CD, et al. The PRISMA 2020 statement: an updated guideline for reporting systematic reviews. BMJ. 2021;372:n71. https://doi.org/10.1136/bmj.n71',
    'REF_PYMUPDF':       'Artifex Software. PyMuPDF (Version 1.x) [software]. 2024. Available from: https://pymupdf.readthedocs.io',
    'REF_BERTOPIC':      'Grootendorst M. BERTopic: neural topic modeling with a class-based TF-IDF procedure. arXiv preprint arXiv:2203.05794. 2022. https://doi.org/10.48550/arXiv.2203.05794',
    'REF_SBERT':         'Reimers N, Gurevych I. Sentence-BERT: sentence embeddings using siamese BERT-networks. In: Proceedings of the 2019 Conference on Empirical Methods in Natural Language Processing (EMNLP). 2019. https://doi.org/10.18653/v1/D19-1410',
    'REF_UMAP':          'McInnes L, Healy J, Melville J. UMAP: uniform manifold approximation and projection for dimension reduction. arXiv preprint arXiv:1802.03426. 2018. https://doi.org/10.48550/arXiv.1802.03426',
    'REF_HDBSCAN':       'Campello RJGB, Moulavi D, Sander J. Density-based clustering based on hierarchical density estimates. In: Advances in Knowledge Discovery and Data Mining. PAKDD 2013. Lecture Notes in Computer Science, vol 7819. Springer; 2013. p. 160-172. https://doi.org/10.1007/978-3-642-37456-2_14',
    'REF_VOS':           'van Eck NJ, Waltman L. Software survey: VOSviewer, a computer program for bibliometric mapping. Scientometrics. 2010;84(2):523-538. https://doi.org/10.1007/s11192-009-0146-3',
    'REF_SAMUELSON':     'Samuelson W, Zeckhauser R. Status quo bias in decision making. J Risk Uncertain. 1988;1(1):7-59. https://doi.org/10.1007/BF00055564',
    'REF_DINEV':         'Dinev T, Hart P. An extended privacy calculus model for e-commerce transactions. Inf Syst Res. 2006;17(1):61-80. https://doi.org/10.1287/isre.1060.0080',
}

# ── Load eligibility data for corpus paper citations ────────────────────────
df_el = pd.read_excel(BASE / 'corpus' / 'eligibility_review.xlsx', sheet_name='Eligibility')
df_ex = pd.read_excel(BASE / 'corpus' / 'eligibility_review.xlsx', sheet_name='Data Extraction')

def format_paper_ref(pid):
    row_ex = df_ex[df_ex['ID'] == pid]
    if row_ex.empty:
        return f'{pid} [Citation not found — verify manually]'
    title = str(row_ex.iloc[0]['Title']).strip()
    norm  = title.lower().strip()
    # Exact match first, then partial (handles case/spacing variants)
    row_el = df_el[df_el['title'].str.lower().str.strip() == norm]
    if row_el.empty:
        row_el = df_el[df_el['title'].str.lower().str.strip().str.contains(
            re.escape(norm[:40]), na=False)]
    if row_el.empty:
        return f'{title}. [Authors/journal not found — verify manually]'
    r = row_el.iloc[0]
    authors = str(r.get('authors', '')).strip()
    year    = str(r.get('year', '')).strip()
    source  = str(r.get('source', '')).strip()
    doi     = str(r.get('doi', '')).strip()
    if authors in ('', 'nan'): authors = '[Authors not available]'
    if source in ('', 'nan'):  source  = '[Journal not available — verify manually]'
    doi_str = f' https://doi.org/{doi}' if doi not in ('', 'nan') else ' [DOI not available — verify manually]'
    title_fmt = title[0].upper() + title[1:] if title else title
    return f'{authors}. {title_fmt}. {source}. {year}.{doi_str}'

excluded = {'P24','P41','P45'}
pid_citations = {}
for _, row in df_ex.iterrows():
    pid = str(row.get('ID','')).strip()
    if pid and pid not in excluded:
        pid_citations[pid] = format_paper_ref(pid)

# ── Read and clean section texts ─────────────────────────────────────────────
section_order = [
    BASE / 'manuscript' / 'abstract.txt',
    BASE / 'manuscript' / 'introduction.txt',
    BASE / 'manuscript' / 'methodology.txt',
    BASE / 'manuscript' / 'findings.txt',
    BASE / 'manuscript' / 'discussion.txt',
    BASE / 'manuscript' / 'conclusion.txt',
]

def clean_section(path):
    with open(path, encoding='utf-8') as f:
        text = f.read()
    idx = text.find('\n---')
    if idx != -1:
        text = text[:idx]
    return text.strip()

full_text = '\n\n'.join(clean_section(p) for p in section_order) + '\n\n'

# ── Pattern to identify individual citation tokens ───────────────────────────
# Matches P01..P99 and REF_XXXXX inside bracket groups
TOKEN_RE = re.compile(r'\b(P\d+|REF_[A-Z0-9_]+)\b')

# ── First pass: collect order of first appearance ────────────────────────────
seen  = {}   # tag -> ref number
order = []   # tags in first-appearance order

for m in TOKEN_RE.finditer(full_text):
    tag = m.group(1)
    if tag not in seen:
        seen[tag] = len(order) + 1
        order.append(tag)

print(f'Total unique citation tags: {len(order)}')
print(f'  PXX corpus papers : {sum(1 for t in order if t.startswith("P"))}')
print(f'  REF_X other refs  : {sum(1 for t in order if t.startswith("REF"))}')

# ── Second pass: replace tokens with numbers inside bracket groups only ───────
# Strategy: find every [...] block, replace only recognised citation tokens
# inside it, leave everything else (Figure 4, Table 1, etc.) unchanged.

BRACKET_RE = re.compile(r'\[([^\]]+)\]')

def replace_citations_in_bracket(m):
    inner = m.group(1)
    # Check if this bracket contains any citation tokens
    tokens = TOKEN_RE.findall(inner)
    if not tokens:
        return m.group(0)   # leave unchanged (Table 1, Figure 4, etc.)
    # Replace each citation token with its number
    def tok_repl(tm):
        tag = tm.group(1)
        num = seen.get(tag)
        return str(num) if num else tag
    new_inner = TOKEN_RE.sub(tok_repl, inner)
    return f'[{new_inner}]'

numbered_text = BRACKET_RE.sub(replace_citations_in_bracket, full_text)

# ── Verify: no citation tokens remain unreplaced ─────────────────────────────
remaining_raw = TOKEN_RE.findall(numbered_text)
# Filter out false positives (single-char matches are not citations)
remaining = [t for t in remaining_raw if t.startswith('REF_') or
             (t.startswith('P') and len(t) >= 3)]
if remaining:
    print(f'WARNING — unreplaced tokens: {set(remaining)}')
else:
    print('All citation tokens replaced.')

# ── Build reference list ─────────────────────────────────────────────────────
ref_lines = ['REFERENCES\n']
needs_verify = []
for tag in order:
    num = seen[tag]
    if tag.startswith('REF_'):
        ref_str = REF_STRINGS.get(tag, f'[{tag}] citation not found — verify manually')
    else:
        ref_str = pid_citations.get(tag, f'[{tag}] not found')
    if 'verify manually' in ref_str or 'not found' in ref_str:
        needs_verify.append(f'[{num}] {tag}')
    ref_lines.append(f'[{num}] {ref_str}')

ref_text = '\n'.join(ref_lines)

# ── AI disclosure ────────────────────────────────────────────────────────────
disclosure = (
    'AI DISCLOSURE\n'
    'During the preparation of this work the authors used Claude Code (Anthropic) '
    'to assist with language editing and code development for the computational '
    'pipeline. The authors reviewed and edited all content and take full '
    'responsibility for the published article.\n'
)

# ── Write manuscript_full.txt ─────────────────────────────────────────────────
out_full = BASE / 'manuscript' / 'manuscript_full.txt'
with open(out_full, 'w', encoding='utf-8') as f:
    f.write(numbered_text)
    f.write('\n\n')
    f.write(disclosure)
    f.write('\n\n')
    f.write(ref_text)
print(f'Written: {out_full.name}')

# ── Write reference_list.txt ─────────────────────────────────────────────────
out_refs = BASE / 'manuscript' / 'reference_list.txt'
with open(out_refs, 'w', encoding='utf-8') as f:
    f.write(ref_text)
print(f'Written: {out_refs.name}')

# ── Table 1: clean data extraction ──────────────────────────────────────────
df_t1 = pd.read_csv(BASE / 'results' / 'table1_data_extraction.csv')
df_t1 = df_t1[~df_t1['ID'].isin(excluded)].copy()
df_t1 = df_t1.drop(columns=['Reference'], errors='ignore')

el_map = {}
for _, row in df_el.iterrows():
    norm = str(row['title']).lower().strip()
    el_map[norm] = {'authors': str(row.get('authors','')), 'year': str(row.get('year',''))}

def make_ref_label(title):
    norm = str(title).lower().strip()
    meta = el_map.get(norm, {})
    authors = meta.get('authors','')
    year    = meta.get('year','')
    if not authors or authors == 'nan':
        return year or ''
    parts = [a.strip() for a in authors.split(',')]
    last  = parts[0].strip().split()[-1]
    return f'{last} et al. ({year})' if len(parts) > 1 else f'{last} ({year})'

df_t1.insert(1, 'Citation', df_t1['Title'].apply(make_ref_label))
df_t1.replace('nan', '', inplace=True)
out_t1 = BASE / 'results' / 'table1_final.csv'
df_t1.to_csv(out_t1, index=False, encoding='utf-8-sig')
print(f'Written: {out_t1.name}  ({len(df_t1)} rows)')

# ── Table 2: BERTopic theme summary ─────────────────────────────────────────
df_t2 = pd.read_csv(BASE / 'results' / 'theme_summary.csv')
cols = [c for c in ['Theme','Sentences (n)','Papers (primary)','Papers (any coverage)','Top representative terms']
        if c in df_t2.columns]
df_t2_clean = df_t2[cols].sort_values('Sentences (n)', ascending=False).reset_index(drop=True)
out_t2 = BASE / 'results' / 'table2_themes.csv'
df_t2_clean.to_csv(out_t2, index=False, encoding='utf-8-sig')
print(f'Written: {out_t2.name}')

# ── Final summary ────────────────────────────────────────────────────────────
print(f'\nReference list: {len(order)} entries')
if needs_verify:
    print(f'Items needing manual verification ({len(needs_verify)}):')
    for nv in needs_verify:
        print(f'  {nv}')
else:
    print('No items require manual verification.')
