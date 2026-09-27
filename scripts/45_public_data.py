"""
Abstract-free public copies of the working files, for the public GitHub repository.

The working files contain abstracts (database exports, record lists, screening workbooks) or sentences
taken from abstracts (BERTopic outputs). They stay local and untracked (see .gitignore); this script
writes versions without that text into public_data/, which is committed.

Outputs (public_data/):
  eligibility_review_public.xlsx     master workbook, 'abstract' column removed
  search2_screening_public.xlsx      screening workbook, abstract columns removed
  search2_records.csv                merged Search 2 records (Scopus + OpenAlex), no abstracts
  search1_screen_pass.csv / search1_screen_fail.csv   Search 1 keyword screen, no abstracts
  search2_bertopic_topics.csv        topics and top words, no representative sentences
  search2_theme_map.csv              topic -> theme mapping, no representative sentences
  search2_bertopic_assignments.csv   sentence-level topic/theme assignments by paper and sentence number
  search1_bertopic_topics.csv / search1_bertopic_assignments.csv   same for the Search 1 model
  README.md
"""

import sys, re
from pathlib import Path
import pandas as pd

sys.stdout.reconfigure(encoding='utf-8')

BASE = Path(Path(__file__).resolve().parent.parent)
PUB  = BASE / 'public_data'
TEXT_COLS = re.compile(r'^(abstract|sentence|representative_sent|representative sentence)$', re.I)


def drop_text(df):
    return df[[c for c in df.columns if not TEXT_COLS.match(str(c))]]


def workbook(src, dst):
    sheets = pd.read_excel(src, sheet_name=None)
    with pd.ExcelWriter(dst) as w:
        for name, df in sheets.items():
            drop_text(df).to_excel(w, sheet_name=name, index=False)


def assignments(src, dst):
    d = pd.read_csv(src)
    d.insert(1, 'Sentence_no', d.groupby('Paper_ID').cumcount() + 1)
    drop_text(d).drop(columns=[c for c in ['Title'] if c in d]).to_csv(dst, index=False, encoding='utf-8-sig')


def main():
    PUB.mkdir(exist_ok=True)
    workbook(BASE / 'corpus' / 'eligibility_review.xlsx', PUB / 'eligibility_review_public.xlsx')
    workbook(BASE / 'corpus' / 'search2_screening.xlsx', PUB / 'search2_screening_public.xlsx')
    drop_text(pd.read_csv(BASE / 'corpus' / 'search2_merged.csv')).to_csv(PUB / 'search2_records.csv', index=False,
                                                                         encoding='utf-8-sig')
    for s in ['pass', 'fail']:
        drop_text(pd.read_csv(BASE / 'corpus' / f'screen_{s}.csv')).to_csv(PUB / f'search1_screen_{s}.csv',
                                                                         index=False, encoding='utf-8-sig')
    R2, R1 = BASE / 'results' / 'search2', BASE / 'results'
    drop_text(pd.read_csv(R2 / 'bertopic_topics.csv')).to_csv(PUB / 'search2_bertopic_topics.csv', index=False,
                                                               encoding='utf-8-sig')
    drop_text(pd.read_csv(R2 / 'theme_map.csv')).to_csv(PUB / 'search2_theme_map.csv', index=False, encoding='utf-8-sig')
    assignments(R2 / 'bertopic_doc_topics.csv', PUB / 'search2_bertopic_assignments.csv')
    drop_text(pd.read_csv(R1 / 'bertopic_topics.csv')).to_csv(PUB / 'search1_bertopic_topics.csv', index=False,
                                                               encoding='utf-8-sig')
    assignments(R1 / 'bertopic_doc_topics.csv', PUB / 'search1_bertopic_assignments.csv')

    (PUB / 'README.md').write_text(
        '# Public data\n\n'
        'Abstract-free copies of the working files used in the review. Database exports, abstracts, and '
        'sentences taken from abstracts are not redistributed, because the text belongs to the publishers and '
        'the database providers; abstracts can be retrieved through the DOIs listed in the files.\n\n'
        '| File | Contents |\n|---|---|\n'
        '| `eligibility_review_public.xlsx` | Screening and data extraction master file (Search 1 and Search 2) |\n'
        '| `search2_screening_public.xlsx` | Title/abstract screening workbook with decisions and decision log |\n'
        '| `search2_records.csv` | All Search 2 records after deduplication (Scopus and OpenAlex) |\n'
        '| `search1_screen_pass.csv`, `search1_screen_fail.csv` | Search 1 keyword screen |\n'
        '| `search2_bertopic_topics.csv`, `search2_theme_map.csv` | BERTopic topics, top words, and theme mapping |\n'
        '| `search2_bertopic_assignments.csv` | Topic and theme of each abstract sentence, by paper and sentence number |\n'
        '| `search1_bertopic_*.csv` | Same for the earlier (Search 1) model |\n\n'
        'Regenerate with `python scripts/45_public_data.py` (requires the local working files).\n',
        encoding='utf-8')

    # guard: nothing written here may contain abstract text
    for f in PUB.iterdir():
        frames = pd.read_excel(f, sheet_name=None).values() if f.suffix == '.xlsx' else \
                 [pd.read_csv(f)] if f.suffix == '.csv' else []
        for df in frames:
            bad = [c for c in df.columns if TEXT_COLS.match(str(c))]
            assert not bad, f'{f.name} still has text columns {bad}'
    print(sorted(p.name for p in PUB.iterdir()))


if __name__ == '__main__':
    main()
