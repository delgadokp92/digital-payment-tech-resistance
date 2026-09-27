"""
Stage 5b (Search 2) — merge the 60 BERTopic topics from 37_bertopic_search2.py into analytic themes.

Grouping is an interpretive decision made from each topic's top words and representative sentences
(see results/search2/bertopic_topics.csv). Topics describing research methods rather than content
(survey administration, SEM/SPSS, limitations/future research) are kept out of the thematic synthesis
and reported separately, instead of being merged into a methods theme as in Search 1.

Outputs (results/search2/):
  theme_map.csv        topic -> theme
  theme_summary.csv    sentences / papers per theme (outliers and method topics excluded)
  bertopic_doc_topics.csv gains a 'Theme' column
"""

import sys
from pathlib import Path
import pandas as pd

sys.stdout.reconfigure(encoding='utf-8')

BASE = Path(Path(__file__).resolve().parent.parent)
OUT  = BASE / 'results' / 'search2'

METHOD = 'Methodological / generic (not synthesised)'
THEMES = {
    'IRT framework & barrier typology':                     [5, 6, 11, 16, 26, 34, 38, 40, 53, 55],
    'Status quo, inertia & switching from cash':             [14, 24, 30, 33, 48, 61],
    'Cash persistence, partial resistance & full adoption':  [9, 10, 41, 45],
    'Post-adoption resistance: continuance & service failure': [4, 27, 29, 47, 56],
    'Risk, trust, privacy & security':                       [19, 21, 25, 37, 43, 49],
    'Biometric payment & technology anxiety':                [15, 62],
    'Financial inclusion, equity & exclusion':               [3, 7, 13, 22, 31, 44, 52, 60],
    'Demographic barriers (age, gender)':                    [32],
    'Adoption-model framing (TAM/UTAUT/value)':              [0, 17, 18, 23, 39, 50, 54],
    'Contextual shocks & institutions (pandemic, policy, religion)': [8, 20, 28],
    METHOD:                                                  [1, 2, 12, 35, 36, 42, 46, 51, 57, 58, 59],
}

# First top word of each topic in the run this mapping was made for. BERTopic renumbers topics when the
# input changes even slightly, so the mapping is refused unless the topics are the same ones.
SIGNATURE = {0: 'mps', 1: 'sampling', 2: 'sem', 3: 'digital', 4: 'continuance', 5: 'adoption', 6: 'barrier', 7: 'digital', 8: 'covid', 9: 'dpms', 10: 'cash', 11: 'resistance theory', 12: 'limitations', 13: 'inclusion', 14: 'mobile payment', 15: 'facial', 16: 'mobile wallet', 17: 'adoption mobile', 18: 'mobile', 19: 'frp', 20: 'zakat', 21: 'privacy', 22: 'transit', 23: 'cashless', 24: 'switching', 25: 'trust', 26: 'adopt payment', 27: 'digital wallet', 28: 'demonetization', 29: 'reasons', 30: 'inertia', 31: 'fintech', 32: 'gender', 33: 'cod', 34: 'commerce', 35: 'india', 36: 'mixed', 37: 'contactless payment', 38: 'usage image', 39: 'unified theory', 40: 'irt', 41: 'divide', 42: 'regression', 43: 'trust', 44: 'entrepreneurs', 45: 'bank', 46: 'structural', 47: 'phase', 48: 'switching', 49: 'traits', 50: 'variable', 51: 'market', 52: 'smartphone', 53: 'wallet', 54: 'medical', 55: 'risk barriers', 56: 'decision', 57: 'survey', 58: 'data', 59: 'interesting', 60: 'weavers', 61: 'academic', 62: 'frmps'}


def main():
    topic_to_theme = {t: th for th, ts in THEMES.items() for t in ts}
    assert len(topic_to_theme) == sum(len(v) for v in THEMES.values()), 'topic listed twice'

    topics = pd.read_csv(OUT / 'bertopic_topics.csv')
    found = dict(zip(topics.Topic, topics.Label_top6.str.split(',').str[0].str.strip()))
    if found != SIGNATURE:
        sys.exit('Topics differ from the run this mapping was made for (BERTopic output changed). '
                 'Re-derive THEMES and SIGNATURE from results/search2/bertopic_topics.csv.')
    assert set(topic_to_theme) == set(SIGNATURE), 'mapping does not cover exactly the modelled topics'

    topics['Theme'] = topics.Topic.map(topic_to_theme)
    topics[['Topic', 'Theme', 'Count', 'N_papers', 'Label_top6', 'Representative_sent']] \
        .sort_values(['Theme', 'Count'], ascending=[True, False]).to_csv(OUT / 'theme_map.csv', index=False,
                                                                         encoding='utf-8-sig')

    docs = pd.read_csv(OUT / 'bertopic_doc_topics.csv')
    docs['Theme'] = docs.Topic.map(topic_to_theme).fillna('Outlier')
    docs.to_csv(OUT / 'bertopic_doc_topics.csv', index=False, encoding='utf-8-sig')

    content = docs[~docs.Theme.isin(['Outlier', METHOD])]
    n_papers = docs.Paper_ID.nunique()
    summ = (content.groupby('Theme')
            .agg(Sentences=('Sentence', 'size'), Papers=('Paper_ID', 'nunique'),
                 Paper_IDs=('Paper_ID', lambda s: '; '.join(sorted(set(s), key=lambda p: int(p[1:]))))))
    summ['Topics'] = [', '.join(map(str, THEMES[t])) for t in summ.index]
    summ['Pct_content_sentences'] = (100 * summ.Sentences / len(content)).round(1)
    summ['Pct_papers'] = (100 * summ.Papers / n_papers).round(1)
    summ = summ.sort_values('Sentences', ascending=False).reset_index()
    summ.to_csv(OUT / 'theme_summary.csv', index=False, encoding='utf-8-sig')

    print(f'Sentences: {len(docs)} | outliers {(docs.Theme == "Outlier").sum()} | '
          f'methodological {(docs.Theme == METHOD).sum()} | content {len(content)} | papers {n_papers}')
    print(summ[['Theme', 'Sentences', 'Papers', 'Pct_content_sentences', 'Pct_papers']].to_string(index=False))


if __name__ == '__main__':
    main()
