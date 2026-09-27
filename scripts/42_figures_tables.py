"""
Figures and tables for the Financial Innovation manuscript (Search 2, 98 articles).

Outputs (results/search2/):
  Figure1_PRISMA.png            PRISMA 2020 flow diagram (numbers from results/prisma_search2.txt logic)
  Figure2_bertopic_themes.png   articles reached per BERTopic theme (single series)
  table3_extraction.csv         Appendix Table 3: one row per article, author-year citation
  table3_extraction_full.csv    same plus key findings (supplementary material)
  table4_themes.csv             Table 4: BERTopic theme summary
"""

import sys, re
from pathlib import Path
import pandas as pd
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch

sys.stdout.reconfigure(encoding='utf-8')

BASE = Path(Path(__file__).resolve().parent.parent)
OUT  = BASE / 'results' / 'search2'
INK, MUTED, BAR = '#1F2933', '#52606D', '#2F5D8A'
plt.rcParams.update({'font.family': 'DejaVu Sans', 'font.size': 9})

EXCL_LABELS = {'E1': 'Adoption-only focus (E1)', 'E2': 'Technical paper (E2)', 'E3': 'Supply-side perspective (E3)',
               'E4': 'Off-topic or not in English (E4)', 'E5': 'Not a journal article (E5)',
               'E7': 'Secondary study (E7)', 'E9': 'Unranked journal (E9)'}


TERMS = {
    'IRT framework & barrier typology': 'barrier, risk barrier, image, resistance theory, inhibitors',
    'Adoption-model framing (TAM/UTAUT/value)': 'unified theory, acceptance, utaut, adoption, value, readiness',
    'Financial inclusion, equity & exclusion': 'financial inclusion, unbanked, digital wallets, transit, entrepreneurs',
    'Risk, trust, privacy & security': 'privacy concerns, privacy fatigue, initial trust, privacy paradox',
    'Status quo, inertia & switching from cash': 'status quo, incumbent, inertia, mooring, switching intention',
    'Post-adoption resistance: continuance & service failure': 'continuance, discontinuance, local digital, failure',
    'Cash persistence, partial resistance & full adoption': 'cash, demand, fully adopt, bank customers',
    'Biometric payment & technology anxiety': 'facial recognition, frmps, stressors, overload',
    'Contextual shocks & institutions (pandemic, policy, religion)': 'covid, pandemic, demonetization, zakat',
    'Demographic barriers (age, gender)': 'gender, moderating effect, females',
}


def prisma_numbers():
    fd = pd.read_csv(BASE / 'corpus' / 'search2_final_decisions.csv')
    es = pd.read_excel(BASE / 'corpus' / 'eligibility_review.xlsx', sheet_name='Eligibility Search2')
    scopus, openalex = 389, 1437
    dup = scopus + openalex - len(fd) + (fd.decided_by == 'Duplicate').sum()
    e9a = (fd.decided_by == 'E9 journal filter').sum()
    screened = len(fd) - (fd.decided_by == 'Duplicate').sum() - e9a
    ta = fd[(fd.final == 'no') & ~fd.decided_by.isin(['E9 journal filter', 'Duplicate'])]
    ta_codes = ta.final_code.replace({'E2, E3': 'E2'}).value_counts()
    sought = es[es.ta_decision == 'yes']
    not_ret = (sought.ft_decision == 'pending').sum()
    ft_ex = sought[sought.ft_decision == 'no'].ft_code.value_counts()
    other = 1
    included = (sought.ft_decision == 'yes').sum() + other
    return dict(scopus=scopus, openalex=openalex, dup=dup, e9a=e9a, screened=screened, ta_ex=len(ta),
                ta_codes=ta_codes, sought=len(sought), not_ret=not_ret, assessed=len(sought) - not_ret,
                ft_ex=ft_ex, other=other, included=included)


LINE_H, PAD = 2.75, 2.0         # height of one text line and vertical padding, in axis units


def box_h(text):
    return text.count('\n') * LINE_H + LINE_H + 2 * PAD


def box(ax, x, y_top, w, text, fill='white', bold=False, h=None):
    """Draw a box whose top edge is at y_top; height fits the text unless h is given. Returns bottom y."""
    h = h or box_h(text)
    ax.add_patch(FancyBboxPatch((x, y_top - h), w, h, boxstyle='square,pad=0', fc=fill, ec=INK, lw=0.9))
    ax.text(x + w / 2, y_top - h / 2, text, ha='center', va='center', fontsize=8.3, color=INK,
            fontweight='bold' if bold else 'normal', linespacing=1.45)
    return y_top - h


def arrow(ax, x1, y1, x2, y2):
    ax.annotate('', xy=(x2, y2), xytext=(x1, y1),
                arrowprops=dict(arrowstyle='-|>', color=INK, lw=0.9, shrinkA=0, shrinkB=0))


def figure1(n):
    """PRISMA 2020 flow diagram. Rows are laid out top-down; each row is as tall as its taller box,
    and all line breaks are explicit (no automatic wrapping), so text cannot leave its box."""
    L, W, R, WR, GAP = 8, 40, 56, 42, 4.5          # left x/width, right x/width, vertical gap between rows
    ta = '\n'.join(f'{EXCL_LABELS[c]}: {k}' for c, k in sorted(n['ta_codes'].items()))
    ft = '\n'.join(f'{EXCL_LABELS[c]}: {k}' for c, k in sorted(n['ft_ex'].items()))
    rows = [
        ('Identification',
         f'Records identified from databases\n(n = {n["scopus"] + n["openalex"]:,})\n'
         f'Scopus (n = {n["scopus"]})\nOpenAlex (n = {n["openalex"]:,})',
         f'Records removed before screening:\nDuplicate records (n = {n["dup"]})\n'
         f'OpenAlex-only records in journals\nnot indexed in Scopus (n = {n["e9a"]})'),
        ('Screening', f'Records screened\n(n = {n["screened"]})',
         f'Records excluded (n = {n["ta_ex"]})\n' + ta),
        ('Screening', f'Reports sought for retrieval\n(n = {n["sought"]})',
         f'Reports not retrieved\n(n = {n["not_ret"]})'),
        ('Screening', f'Reports assessed for eligibility\n(n = {n["assessed"]})',
         f'Reports excluded (n = {n["ft_ex"].sum()})\n' + ft),
    ]
    other = (f'Identified via other methods:\narticle from an earlier search\n'
             f'not matched by the search strings\n(n = {n["other"]})')
    incl = f'Studies included in review\n(n = {n["included"]})'

    total = (sum(max(box_h(a), box_h(b)) for _, a, b in rows) + box_h(other) + box_h(incl)
             + GAP * (len(rows) + 1))
    fig, ax = plt.subplots(figsize=(8.4, 8.4 * (total + 4) / 100))
    ax.set_xlim(0, 100)
    ax.set_ylim(0, total + 4)
    ax.axis('off')

    y, bands, prev_bottom = total + 2, {}, None
    for stage, left, right in rows:
        h = max(box_h(left), box_h(right))
        bottom = box(ax, L, y, W, left, h=h)
        box(ax, R, y, WR, right, h=h)
        arrow(ax, L + W, y - h / 2, R, y - h / 2)
        if prev_bottom is not None:
            arrow(ax, L + W / 2, prev_bottom, L + W / 2, y)
        top = bands.get(stage, (y, None))[0]
        bands[stage] = (top, bottom)
        prev_bottom, y = bottom, bottom - GAP

    other_bottom = box(ax, R, y, WR, other, fill='#F3F4F6')
    y = other_bottom - GAP
    inc_bottom = box(ax, L, y, W, incl, bold=True)
    arrow(ax, L + W / 2, prev_bottom, L + W / 2, y)
    arrow(ax, R + WR / 2, other_bottom, L + W, y - box_h(incl) / 2)
    bands['Included'] = (y, inc_bottom)

    for stage, (top, bottom) in bands.items():      # stage labels in a shaded side band
        ax.add_patch(FancyBboxPatch((1, bottom), 4.5, top - bottom, boxstyle='square,pad=0',
                                    fc='#E4E7EB', ec='none'))
        ax.text(3.25, (top + bottom) / 2, stage, rotation=90, ha='center', va='center', fontsize=7.2,
                color=INK, fontweight='bold')

    fig.savefig(OUT / 'Figure1_PRISMA.png', dpi=300, bbox_inches='tight', facecolor='white')
    plt.close(fig)


def figure4():
    t = pd.read_csv(OUT / 'theme_summary.csv').sort_values('Papers')
    fig, ax = plt.subplots(figsize=(7.6, 4.4))
    bars = ax.barh(t.Theme, t.Papers, height=0.62, color=BAR, zorder=3)
    for b, v in zip(bars, t.Papers):
        ax.text(v + 0.8, b.get_y() + b.get_height() / 2, str(v), va='center', ha='left', fontsize=8.5, color=INK)
    ax.set_xlabel('Articles with at least one sentence in the theme (of 98)', fontsize=9, color=MUTED)
    ax.set_xlim(0, 60)
    ax.grid(axis='x', color='#E4E7EB', lw=0.8, zorder=0)
    for s in ['top', 'right', 'left']:
        ax.spines[s].set_visible(False)
    ax.spines['bottom'].set_color('#9AA5B1')
    ax.tick_params(axis='y', length=0, labelsize=8.5, colors=INK)
    ax.tick_params(axis='x', colors=MUTED, labelsize=8)
    fig.tight_layout()
    fig.savefig(OUT / 'Figure2_bertopic_themes.png', dpi=300, bbox_inches='tight', facecolor='white')
    plt.close(fig)


def tables():
    ex = pd.read_excel(BASE / 'corpus' / 'eligibility_review.xlsx', sheet_name='Data Extraction')
    ex = ex[ex['Search 2 status'].astype(str).str.startswith('included')].copy()
    cite = dict(pd.read_csv(OUT / 'citation_labels.csv').values)
    prof = pd.read_csv(OUT / 'paper_profile.csv').set_index('ID')
    ex['Citation'] = ex.ID.map(cite)
    ex['Form of resistance'] = ex.ID.map(prof.forms)
    ex['Country'] = ex.ID.map(prof.countries).fillna('')
    ex.loc[ex.Country == '', 'Country'] = ex['Country Context']
    ex['sortkey'] = ex.Citation.str.lower()
    cols = ['Citation', 'Country', 'Method', 'Sample Size', 'Payment Type', 'Theory Framework',
            'Form of resistance', 'Resistance Drivers']
    t3 = ex.sort_values('sortkey')[cols + ['Key Finding']].rename(columns={
        'Sample Size': 'N', 'Payment Type': 'Payment type', 'Theory Framework': 'Theory',
        'Resistance Drivers': 'Resistance drivers', 'Key Finding': 'Key finding'})
    t3 = t3.fillna('').astype(str).replace({'nan': ''})
    t3.drop(columns=['Key finding']).to_csv(OUT / 'table3_extraction.csv', index=False, encoding='utf-8-sig')
    t3.to_csv(OUT / 'table3_extraction_full.csv', index=False, encoding='utf-8-sig')

    s = pd.read_csv(OUT / 'theme_summary.csv')
    # top terms as quoted in Section 4.2; each must occur in the top-12 words of one of the theme's topics
    tm = pd.read_csv(OUT / 'theme_map.csv')
    top12 = dict(pd.read_csv(OUT / 'bertopic_topics.csv')[['Topic', 'Top_12_words']].values)
    for th, words in TERMS.items():
        vocab = ' | '.join(top12[t] for t in tm[tm.Theme == th].Topic)
        missing = [w for w in words.split(', ') if w.lower() not in vocab.lower()]
        assert not missing, f'{th}: terms not in its topics: {missing}'
    terms = TERMS
    primary = pd.read_csv(OUT / 'paper_profile.csv').primary_theme.value_counts()
    t4 = pd.DataFrame({
        'Theme': s.Theme, 'Topics (n)': s.Topics.str.count(',') + 1, 'Sentences (n)': s.Sentences,
        'Share of content sentences (%)': s.Pct_content_sentences, 'Articles (n)': s.Papers,
        'Articles, primary theme (n)': s.Theme.map(primary).fillna(0).astype(int),
        'Top terms': s.Theme.map(terms)}).sort_values('Articles (n)', ascending=False)
    t4.to_csv(OUT / 'table4_themes.csv', index=False, encoding='utf-8-sig')
    return t3, t4


def main():
    n = prisma_numbers()
    assert n['screened'] - n['ta_ex'] == n['sought'] and n['assessed'] - n['ft_ex'].sum() + n['other'] == n['included'], n
    figure1(n)
    figure4()
    t3, t4 = tables()
    print({k: (v if not hasattr(v, 'to_dict') else v.to_dict()) for k, v in n.items()})
    print(f'Table 3: {len(t3)} rows | Table 4: {len(t4)} themes')
    print(t4.to_string(index=False, max_colwidth=60))


if __name__ == '__main__':
    main()
