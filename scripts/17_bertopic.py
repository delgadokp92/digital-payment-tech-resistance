"""
Stage 5 — BERTopic topic modelling on 53 eligible papers.

Input:  abstracts from Eligibility sheet (YES papers only, matched to Data Extraction IDs)
Method: sentence-level splitting → BERTopic (sentence-BERT + UMAP + HDBSCAN + c-TF-IDF)

Outputs (results/):
  bertopic_topics.csv       topic table: ID, label, count, top words, representative sentence
  bertopic_doc_topics.csv   sentence-level assignments
  bertopic_paper_topics.csv paper-level primary topic (majority vote across sentences)
  bertopic_vis.html         interactive scatter plot (visualize_topics)
  bertopic_bars.html        top-words bar chart per topic (visualize_barchart)
"""

import sys, re, warnings
import pandas as pd
import numpy as np
from pathlib import Path

warnings.filterwarnings('ignore')
sys.stdout.reconfigure(encoding='utf-8')

from bertopic import BERTopic
from sentence_transformers import SentenceTransformer
from umap import UMAP
from hdbscan import HDBSCAN
from sklearn.feature_extraction.text import CountVectorizer

# ── Paths ──────────────────────────────────────────────────────────────────────
BASE = Path(r"D:\Research & Publications\review_DigPay-techResistance")
XLSX = BASE / 'corpus' / 'eligibility_review.xlsx'
OUT  = BASE / 'results'
OUT.mkdir(exist_ok=True)

# ── 1. Load data ───────────────────────────────────────────────────────────────
print('Loading Data Extraction sheet...')
df_ex = pd.read_excel(XLSX, sheet_name='Data Extraction')
df_ex['_title_key'] = df_ex['Title'].str.lower().str.strip()

print('Loading Eligibility sheet for full abstracts...')
df_el = pd.read_excel(XLSX, sheet_name='Eligibility')
df_el['_title_key'] = df_el['title'].str.lower().str.strip()

# Keep only YES papers in eligibility
yes_titles = set(df_el[df_el['eligible'].str.lower() == 'yes']['_title_key'])

# Merge: Data Extraction rows that have a YES abstract
df = df_ex.merge(
    df_el[df_el['eligible'].str.lower() == 'yes'][['_title_key', 'abstract']],
    on='_title_key', how='inner'
)

# Exclude IDs known-excluded from analysis (P28=E8, P24=E3, P45=E1, P41=E7)
EXCLUDED = {'P28', 'P24', 'P45', 'P41'}
df = df[~df['ID'].isin(EXCLUDED)].copy()
df = df[df['abstract'].notna() & (df['abstract'].astype(str).str.len() > 30)].copy()
df = df.reset_index(drop=True)

print(f'Papers with abstracts: {len(df)}')

# ── 2. Sentence splitting ──────────────────────────────────────────────────────
SENT_RE = re.compile(r'(?<=[.!?])\s+(?=[A-Z])')

def split_sentences(text):
    text = str(text).strip()
    # Split on sentence boundaries (capital letter after . ! ?)
    sents = SENT_RE.split(text)
    out = []
    for s in sents:
        s = s.strip()
        if len(s) > 30:
            out.append(s)
    return out

docs  = []   # sentence strings
d_pid = []   # paper ID for each sentence
d_ttl = []   # paper title for each sentence

for _, row in df.iterrows():
    pid   = str(row['ID'])
    title = str(row['Title'])
    text  = str(row['abstract'])
    for sent in split_sentences(text):
        docs.append(sent)
        d_pid.append(pid)
        d_ttl.append(title[:70])

print(f'Sentences for modelling: {len(docs)}')

# ── 3. BERTopic components ─────────────────────────────────────────────────────
print('\nInitialising models...')

embedding_model = SentenceTransformer('all-MiniLM-L6-v2')

# UMAP — tuned for small corpus
umap_model = UMAP(
    n_neighbors=min(12, len(docs) // 10),
    n_components=5,
    min_dist=0.0,
    metric='cosine',
    random_state=42,
)

# HDBSCAN — min_cluster_size appropriate for ~350 sentences
hdbscan_model = HDBSCAN(
    min_cluster_size=5,
    min_samples=2,
    metric='euclidean',
    cluster_selection_method='eom',
    prediction_data=True,
)

# CountVectorizer — capture domain bigrams
vectorizer = CountVectorizer(
    ngram_range=(1, 2),
    stop_words='english',
    min_df=2,
    max_features=5000,
)

topic_model = BERTopic(
    embedding_model=embedding_model,
    umap_model=umap_model,
    hdbscan_model=hdbscan_model,
    vectorizer_model=vectorizer,
    top_n_words=12,
    min_topic_size=4,
    calculate_probabilities=False,
    verbose=True,
)

# ── 4. Fit ─────────────────────────────────────────────────────────────────────
print('\nFitting BERTopic...')
topics, _ = topic_model.fit_transform(docs)

n_topics = len(set(t for t in topics if t >= 0))
n_outliers = sum(1 for t in topics if t == -1)
print(f'\nTopics found: {n_topics}  |  Outlier sentences: {n_outliers}/{len(docs)}')

# ── 5. Build topic table ───────────────────────────────────────────────────────
topic_info = topic_model.get_topic_info()

rows = []
for _, trow in topic_info.iterrows():
    tid = trow['Topic']
    if tid == -1:
        continue
    words  = topic_model.get_topic(tid)          # list of (word, score)
    label  = ', '.join(w for w, _ in words[:6])
    # representative sentence: most central sentence assigned to this topic
    mask   = [i for i, t in enumerate(topics) if t == tid]
    rep_doc = docs[mask[0]] if mask else ''
    rows.append({
        'Topic':               tid,
        'Label_top6':          label,
        'Count':               trow['Count'],
        'Top_12_words':        '; '.join(f'{w} ({s:.3f})' for w, s in words[:12]),
        'Representative_sent': rep_doc,
    })

df_topics = pd.DataFrame(rows).sort_values('Count', ascending=False)
df_topics.to_csv(OUT / 'bertopic_topics.csv', index=False, encoding='utf-8-sig')
print(f'\nTopic table saved ({len(df_topics)} topics).')

# Print summary to console
print('\n' + '='*70)
print(f'BERTOPIC RESULTS — {n_topics} topics from {len(df)} papers ({len(docs)} sentences)')
print('='*70)
for _, r in df_topics.iterrows():
    print(f'\nTopic {r["Topic"]:2d}  (n={r["Count"]:3d})  {r["Label_top6"]}')
    print(f'  Words: {r["Top_12_words"][:100]}')
    print(f'  Rep:   {r["Representative_sent"][:120]}')
print(f'\n[Outliers: {n_outliers} sentences not assigned to any topic]')

# ── 6. Sentence-level output ───────────────────────────────────────────────────
df_docs = pd.DataFrame({
    'Paper_ID':    d_pid,
    'Title':       d_ttl,
    'Sentence':    docs,
    'Topic':       topics,
    'Topic_Label': [
        df_topics.set_index('Topic')['Label_top6'].get(t, 'Outlier')
        if t >= 0 else 'Outlier'
        for t in topics
    ],
})
df_docs.to_csv(OUT / 'bertopic_doc_topics.csv', index=False, encoding='utf-8-sig')

# ── 7. Paper-level assignments (majority vote) ─────────────────────────────────
paper_rows = []
for pid, grp in df_docs.groupby('Paper_ID'):
    title = grp['Title'].iloc[0]
    non_outlier = grp[grp['Topic'] >= 0]
    if len(non_outlier) == 0:
        primary_topic = -1
        primary_label = 'Outlier'
    else:
        primary_topic = non_outlier['Topic'].mode().iloc[0]
        primary_label = df_topics.set_index('Topic')['Label_top6'].get(primary_topic, 'Outlier')
    all_topics = grp[grp['Topic'] >= 0]['Topic_Label'].value_counts().index.tolist()
    paper_rows.append({
        'Paper_ID':      pid,
        'Title':         title,
        'Primary_Topic': primary_topic,
        'Primary_Label': primary_label,
        'All_Topics':    '; '.join(str(t) for t in all_topics),
        'N_sentences':   len(grp),
        'N_assigned':    len(non_outlier),
    })

df_papers = pd.DataFrame(paper_rows).sort_values(['Primary_Topic', 'Paper_ID'])
df_papers.to_csv(OUT / 'bertopic_paper_topics.csv', index=False, encoding='utf-8-sig')
print(f'\nPaper-topic assignments saved ({len(df_papers)} papers).')

# ── 8. Visualisations ─────────────────────────────────────────────────────────
print('\nGenerating visualisations...')
try:
    fig_scatter = topic_model.visualize_topics()
    fig_scatter.write_html(str(OUT / 'bertopic_vis.html'))
    print('  bertopic_vis.html saved.')
except Exception as e:
    print(f'  scatter viz failed: {e}')

try:
    fig_bars = topic_model.visualize_barchart(top_n_topics=min(n_topics, 12), n_words=8)
    fig_bars.write_html(str(OUT / 'bertopic_bars.html'))
    print('  bertopic_bars.html saved.')
except Exception as e:
    print(f'  barchart viz failed: {e}')

try:
    fig_heat = topic_model.visualize_heatmap()
    fig_heat.write_html(str(OUT / 'bertopic_heatmap.html'))
    print('  bertopic_heatmap.html saved.')
except Exception as e:
    print(f'  heatmap viz failed: {e}')

print('\nDone. Check results/ folder.')
