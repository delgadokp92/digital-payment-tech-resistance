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

METHOD = 'Methodological (not synthesised)'
THEMES = {
    'IRT framework & barrier typology':                     [1, 6, 7, 11, 23, 26, 27, 33, 38, 39, 43, 45],
    'Status quo, inertia & switching from cash':             [13, 20, 30, 53, 55],
    'Cash persistence, partial resistance & full adoption':  [9, 10, 22],
    'Post-adoption resistance: continuance & service failure': [12, 35, 46],
    'Trust, privacy & security':                             [25, 28, 29, 34, 36, 42],
    'Biometric payment & technology anxiety':                [19, 54],
    'Financial inclusion, equity & exclusion':               [2, 5, 15, 24, 40, 52],
    'Demographic barriers (age, gender)':                    [37, 48],
    'Adoption-model framing (TAM/UTAUT/value)':              [0, 3, 17, 44, 47, 50],
    'Contextual shocks & institutions (pandemic, policy, religion)': [8, 31, 32, 41],
    METHOD:                                                  [4, 14, 16, 18, 21, 49, 51],
}

# First top word of each topic in the run this mapping was made for. BERTopic renumbers topics when the
# input changes even slightly, so the mapping is refused unless the topics are the same ones.
SIGNATURE = {0: 'mps', 1: 'barrier', 2: 'digital wallets', 3: 'mobile', 4: 'limitations', 5: 'digital',
             6: 'resistance theory', 7: 'adoption', 8: 'covid', 9: 'dpms', 10: 'cash', 11: 'smartphone',
             12: 'continuance', 13: 'mooring', 14: 'sampling', 15: 'inclusion', 16: 'pls', 17: 'mobile',
             18: 'sem', 19: 'recognition', 20: 'inertia', 21: 'india', 22: 'cashless', 23: 'mobile wallet',
             24: 'transit', 25: 'frp', 26: 'adopt payment', 27: 'perceived', 28: 'privacy', 29: 'fintech',
             30: 'cod', 31: 'zakat', 32: 'demonetization', 33: 'service', 34: 'trust', 35: 'reasons',
             36: 'contactless payment', 37: 'gender', 38: 'wallet', 39: 'irt', 40: 'entrepreneurs',
             41: 'variable', 42: 'trust', 43: 'pay', 44: 'tam', 45: 'innovation', 46: 'phase', 47: 'medical',
             48: 'risk barriers', 49: 'interviews', 50: 'valence', 51: 'structural', 52: 'weavers',
             53: 'academic', 54: 'frmps', 55: 'quo'}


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
