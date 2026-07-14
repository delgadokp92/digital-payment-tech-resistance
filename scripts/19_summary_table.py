"""
Generate a manuscript-ready summary table of BERTopic themes.
Outputs: results/theme_summary.csv
"""
import sys, pandas as pd
from pathlib import Path

sys.stdout.reconfigure(encoding='utf-8')

BASE = Path(r"D:\Research & Publications\review_DigPay-techResistance")
XLSX = BASE / 'corpus' / 'eligibility_review.xlsx'
DOC_CSV   = BASE / 'results' / 'bertopic_doc_topics.csv'
PAPER_CSV = BASE / 'results' / 'bertopic_paper_topics.csv'
TOPIC_CSV = BASE / 'results' / 'bertopic_topics.csv'

df_docs   = pd.read_csv(DOC_CSV)
df_papers = pd.read_csv(PAPER_CSV)
df_topics = pd.read_csv(TOPIC_CSV)

# Load Data Extraction for theory/country/method fields
df_ex = pd.read_excel(XLSX, sheet_name='Data Extraction')
df_ex['Paper_ID'] = df_ex['ID'].str.strip()

# ── Per-paper primary theme (majority vote across its sentences) ──────────────
def paper_primary_theme(grp):
    counts = grp['Manual Determined Theme'].value_counts()
    return counts.index[0] if len(counts) else 'Adoption resistance'

paper_theme = (
    df_docs.groupby('Paper_ID')
    .apply(paper_primary_theme)
    .reset_index()
    .rename(columns={0: 'Primary_Theme'})
)

# Also get all themes touched per paper
def paper_all_themes(grp):
    themes = grp['Manual Determined Theme'].dropna().value_counts()
    return '; '.join(themes.index.tolist())

paper_all = (
    df_docs.groupby('Paper_ID')
    .apply(paper_all_themes)
    .reset_index()
    .rename(columns={0: 'All_Themes'})
)

paper_theme = paper_theme.merge(paper_all, on='Paper_ID')

# Which BERTopic topic IDs fall under each theme?
topic_theme_map = df_docs[df_docs['Topic'] >= 0].groupby('Manual Determined Theme')['Topic'].unique()

# ── Theme order for table ─────────────────────────────────────────────────────
THEME_ORDER = [
    'Adoption resistance',
    'IRT framework / barrier typology',
    'Trust, privacy, security',
    'Technology anxiety & acceptance',
    'Financial inclusion & equity',
    'Demographic / age barriers',
    'Pandemic context',
    'Sentiment & NLP methods',
    'MCDM & expert-based methods',
]

# ── Build table rows ──────────────────────────────────────────────────────────
rows = []
for theme in THEME_ORDER:
    # Sentences in theme
    sent_n = (df_docs['Manual Determined Theme'] == theme).sum()

    # Papers whose PRIMARY theme is this
    primary_pids = paper_theme[paper_theme['Primary_Theme'] == theme]['Paper_ID'].tolist()
    primary_n = len(primary_pids)

    # Papers that touch this theme (any sentence)
    touch_pids = paper_theme[paper_theme['All_Themes'].str.contains(theme, regex=False)]['Paper_ID'].tolist()
    touch_n = len(touch_pids)

    # BERTopic topic IDs in this theme
    t_ids = sorted(topic_theme_map.get(theme, []))
    t_ids_str = ', '.join(str(t) for t in t_ids[:6]) + (f' (+{len(t_ids)-6} more)' if len(t_ids) > 6 else '')

    # Top BERTopic words across sentences in this theme
    theme_topics = df_docs[(df_docs['Manual Determined Theme'] == theme) & (df_docs['Topic'] >= 0)]['Topic'].value_counts()
    top_tid = theme_topics.index[0] if len(theme_topics) else None
    if top_tid is not None:
        match = df_topics[df_topics['Topic'] == top_tid]
        top_words = match['Label_top6'].iloc[0] if len(match) else ''
    else:
        top_words = ''

    rows.append({
        'Theme': theme,
        'Sentences (n)': sent_n,
        'Papers (primary)': primary_n,
        'Papers (any coverage)': touch_n,
        'BERTopic IDs': t_ids_str,
        'Top representative terms': top_words,
        'Primary paper IDs': ', '.join(sorted(primary_pids, key=lambda x: int(x[1:]))),
    })

df_table = pd.DataFrame(rows)
df_table.to_csv(BASE / 'results' / 'theme_summary.csv', index=False, encoding='utf-8-sig')

# ── Print manuscript-ready table ──────────────────────────────────────────────
print('THEME SUMMARY TABLE')
print('=' * 100)
header = f"{'Theme':<38} {'Sents':>6} {'Primary':>8} {'Any':>5}  BERTopic IDs"
print(header)
print('-' * 100)
for _, r in df_table.iterrows():
    print(f"{r['Theme']:<38} {r['Sentences (n)']:>6} {r['Papers (primary)']:>8} {r['Papers (any coverage)']:>5}  {r['BERTopic IDs']}")

print()
print('Papers per primary theme:')
print('-' * 100)
for _, r in df_table.iterrows():
    pids = r['Primary paper IDs']
    print(f"  {r['Theme']:<36}  {pids}")
print()
total_primary = df_table['Papers (primary)'].sum()
print(f'Total papers assigned to a primary theme: {total_primary}')
print(f'Saved: results/theme_summary.csv')
