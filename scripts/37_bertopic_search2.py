"""
Stage 5 (Search 2) — BERTopic topic modelling on the 88-paper Search 2 corpus.

Same pipeline and parameters as 17_bertopic.py (so the method section still applies); only the input
corpus changes. Search 1 outputs in results/ are left untouched — outputs go to results/search2/.

Input:
  corpus/eligibility_review.xlsx
    - Data Extraction: papers with 'Search 2 status' starting 'included'
    - Eligibility Search2: rid -> P_ID mapping
    - Eligibility: abstract for papers identified via other methods (P49)
  corpus/search2_screening.xlsx: abstracts from 'All records', overridden by those the author pasted into
    'Yes - verify all'

Outputs (results/search2/): same files as 17_bertopic.py
"""

import sys, re, warnings
import pandas as pd
from pathlib import Path

warnings.filterwarnings('ignore')
sys.stdout.reconfigure(encoding='utf-8')

from bertopic import BERTopic
from sentence_transformers import SentenceTransformer
from umap import UMAP
from hdbscan import HDBSCAN
from sklearn.feature_extraction.text import CountVectorizer

BASE = Path(Path(__file__).resolve().parent.parent)
XLSX = BASE / 'corpus' / 'eligibility_review.xlsx'
SCR  = BASE / 'corpus' / 'search2_screening.xlsx'
OUT  = BASE / 'results' / 'search2'
OUT.mkdir(parents=True, exist_ok=True)

PUBLISHER_BOILERPLATE = 'Inderscience is a global company'   # not an abstract; seen in pasted abstracts


def load_corpus():
    ex = pd.read_excel(XLSX, sheet_name='Data Extraction')
    ex = ex[ex['Search 2 status'].astype(str).str.startswith('included')]
    es = pd.read_excel(XLSX, sheet_name='Eligibility Search2')
    rid_by_pid = dict(zip(es.P_ID, es.rid))
    abstracts = pd.read_excel(SCR, sheet_name='All records').set_index('rid').abstract
    pasted = pd.read_excel(SCR, sheet_name='Yes - verify all').set_index('rid').abstract   # author-completed
    abstracts.update(pasted.dropna())
    el = pd.read_excel(XLSX, sheet_name='Eligibility')
    abs_by_title = dict(zip(el.title.str.lower().str.strip(), el.abstract))

    rows = []
    for r in ex.itertuples():
        rid = rid_by_pid.get(r.ID)
        text = abstracts.get(rid) if isinstance(rid, str) else abs_by_title.get(str(r.Title).lower().strip())
        rows.append({'ID': r.ID, 'Title': r.Title, 'abstract': text})
    df = pd.DataFrame(rows)
    bad = df.abstract.isna() | (df.abstract.astype(str).str.len() <= 30) | \
          df.abstract.astype(str).str.contains(PUBLISHER_BOILERPLATE)
    if bad.any():
        print(f'Papers without a usable abstract (left out of topic modelling): {df[bad].ID.tolist()}')
    return df[~bad].reset_index(drop=True), len(ex)


SENT_RE = re.compile(r'(?<=[.!?])\s+(?=[A-Z])')


def split_sentences(text):
    text = re.sub(r'\s*©.*$', '', str(text).strip())      # drop trailing copyright lines
    return [s.strip() for s in SENT_RE.split(text) if len(s.strip()) > 30]


def main():
    df, n_corpus = load_corpus()
    print(f'Corpus: {n_corpus} papers | with abstracts: {len(df)}')

    docs, d_pid, d_ttl = [], [], []
    for row in df.itertuples():
        for sent in split_sentences(row.abstract):
            docs.append(sent)
            d_pid.append(row.ID)
            d_ttl.append(str(row.Title)[:70])
    print(f'Sentences for modelling: {len(docs)}')

    # identical components to 17_bertopic.py
    topic_model = BERTopic(
        embedding_model=SentenceTransformer('all-MiniLM-L6-v2'),
        umap_model=UMAP(n_neighbors=min(12, len(docs) // 10), n_components=5, min_dist=0.0,
                        metric='cosine', random_state=42),
        hdbscan_model=HDBSCAN(min_cluster_size=5, min_samples=2, metric='euclidean',
                              cluster_selection_method='eom', prediction_data=True),
        vectorizer_model=CountVectorizer(ngram_range=(1, 2), stop_words='english', min_df=2, max_features=5000),
        top_n_words=12, min_topic_size=4, calculate_probabilities=False, verbose=False,
    )
    topics, _ = topic_model.fit_transform(docs)
    n_topics = len(set(t for t in topics if t >= 0))
    n_out = sum(t == -1 for t in topics)
    print(f'Topics found: {n_topics}  |  Outlier sentences: {n_out}/{len(docs)} ({n_out / len(docs):.1%})')

    rows = []
    for tid in sorted(set(topics) - {-1}):
        words = topic_model.get_topic(tid)
        members = [i for i, t in enumerate(topics) if t == tid]
        rows.append({'Topic': tid, 'Label_top6': ', '.join(w for w, _ in words[:6]), 'Count': len(members),
                     'Top_12_words': '; '.join(f'{w} ({s:.3f})' for w, s in words[:12]),
                     'Representative_sent': docs[members[0]],
                     'N_papers': len({d_pid[i] for i in members})})
    df_topics = pd.DataFrame(rows).sort_values('Count', ascending=False)
    df_topics.to_csv(OUT / 'bertopic_topics.csv', index=False, encoding='utf-8-sig')

    labels = df_topics.set_index('Topic').Label_top6
    df_docs = pd.DataFrame({'Paper_ID': d_pid, 'Title': d_ttl, 'Sentence': docs, 'Topic': topics,
                            'Topic_Label': [labels.get(t, 'Outlier') if t >= 0 else 'Outlier' for t in topics]})
    df_docs.to_csv(OUT / 'bertopic_doc_topics.csv', index=False, encoding='utf-8-sig')

    papers = []
    for pid, g in df_docs.groupby('Paper_ID'):
        assigned = g[g.Topic >= 0]
        prim = assigned.Topic.mode().iloc[0] if len(assigned) else -1
        papers.append({'Paper_ID': pid, 'Title': g.Title.iloc[0], 'Primary_Topic': prim,
                       'Primary_Label': labels.get(prim, 'Outlier'),
                       'All_Topics': '; '.join(assigned.Topic_Label.value_counts().index),
                       'N_sentences': len(g), 'N_assigned': len(assigned)})
    pd.DataFrame(papers).sort_values(['Primary_Topic', 'Paper_ID']) \
        .to_csv(OUT / 'bertopic_paper_topics.csv', index=False, encoding='utf-8-sig')

    for name, fn in [('bertopic_vis.html', lambda: topic_model.visualize_topics()),
                     ('bertopic_bars.html', lambda: topic_model.visualize_barchart(top_n_topics=min(n_topics, 12), n_words=8)),
                     ('bertopic_heatmap.html', lambda: topic_model.visualize_heatmap())]:
        try:
            fn().write_html(str(OUT / name))
        except Exception as e:
            print(f'  {name} failed: {e}')

    print(f'\n{"Topic":>5} {"Sent":>5} {"Papers":>6}  Label')
    for r in df_topics.itertuples():
        print(f'{r.Topic:>5} {r.Count:>5} {r.N_papers:>6}  {r.Label_top6}')


if __name__ == '__main__':
    main()
