"""
Supplementary material (Additional file 1) and the Financial Innovation upload folder.

Additional_file_1.xlsx — README plus six sheets:
  S1 Search strategy       exact search strings, filters, dates, record counts
  S2 Eligibility rules     exclusion codes and the decision rules applied during screening
  S3 Screening log         every Search 2 record with title/abstract and full-text decisions (no abstracts)
  S4 Topics to themes      BERTopic topics, sizes, top words, and the theme each was grouped into
  S5 Data extraction       the eight extracted fields and key finding for all 98 included articles
  S6 Keyword clusters      VOSviewer keywords, clusters, occurrences, average publication year

for_submission_FI/ — everything to upload: manuscripts (blind and full), title page and cover letter
(converted to Word), figures numbered as in the text, Additional file 1, and the PRISMA 2020 checklist.
Abstracts and representative sentences are deliberately not included (copyright of the source texts).
"""

import sys, json, shutil, subprocess
from pathlib import Path
import pandas as pd

sys.stdout.reconfigure(encoding='utf-8')

BASE = Path(Path(__file__).resolve().parent.parent)
R2   = BASE / 'results' / 'search2'
MS   = BASE / 'manuscript'
DEST = BASE / 'for_submission_FI'

SCOPUS_STRING = (
    'TITLE-ABS-KEY ( "digital payment*" OR "mobile payment*" OR "cashless payment*" OR "contactless payment*" '
    'OR "electronic payment*" OR "e-payment*" OR "mobile wallet*" OR "digital wallet*" OR "e-wallet*" '
    'OR "QR payment*" OR "QR code payment*" OR "NFC payment*" OR "facial recognition payment*" ) '
    'AND TITLE-ABS-KEY ( resistance OR "non-adoption" OR nonadoption OR reluctan* OR rejection OR inhibitor* '
    'OR barrier* OR obstacle* OR avoidance OR distrust OR discontinu* OR "switching intention*" OR inertia '
    'OR "status quo" ) AND PUBYEAR > 2015 AND PUBYEAR < 2027 AND ( LIMIT-TO ( DOCTYPE , "ar" ) ) '
    'AND ( LIMIT-TO ( SRCTYPE , "j" ) ) AND ( LIMIT-TO ( LANGUAGE , "English" ) ) '
    'AND ( LIMIT-TO ( PUBSTAGE , "final" ) )')

CODES = [
    ('E1', 'Adoption or acceptance focus only; resistance absent or only a secondary moderator'),
    ('E2', 'Technical paper (payment system architecture, cryptographic protocols, security engineering)'),
    ('E3', 'Supply-side, merchant, institutional, or policy perspective, or consumers only as payment recipients'),
    ('E4', 'Domain unrelated to digital payments, or not written in English'),
    ('E5', 'Not a journal article (e.g. conference paper)'),
    ('E7', 'Secondary study (review, meta-analysis, bibliometric analysis)'),
    ('E9', 'Journal not indexed in Scopus, or without an SJR quartile in SCImago 2025'),
    ('E6, E8', 'Used only in an earlier open-access search (abstract only; open-access metadata error); not applied here'),
]
RULES = [
    ('Rule 1', 'Small-business owners studied as users making their own decision about digital payments are '
               'included; studies of the business accepting payments as a merchant are excluded (E3).'),
    ('Rule 2', 'Studies of switching from cash to digital payments are included only if they model inertia, '
               'switching costs, status quo bias, perceived risk, or a similar resistance construct.'),
    ('Rule 3', 'Switching between providers of the same payment technology is excluded (E1); moving to a new '
               'payment technology (e.g. web to mobile payment, QR code to facial recognition payment) is included.'),
    ('Rule 4', 'Adoption models with a block of inhibitors are included when the inhibitors are main constructs '
               'and excluded (E1) when resistance appears only as a moderator.'),
]


def search_sheet():
    oa = json.loads((BASE / 'corpus' / 'raw' / 'search2_openalex_query.json').read_text(encoding='utf-8'))
    return pd.DataFrame([
        {'Database': 'Scopus', 'Date searched': '2026-09-26', 'Fields': 'Title, abstract, keywords',
         'Search string / filter': SCOPUS_STRING, 'Records': 389},
        {'Database': 'OpenAlex (api.openalex.org)', 'Date searched': oa['search_date'], 'Fields': 'Title and abstract',
         'Search string / filter': oa['filter'], 'Records': oa['reported_count']},
        {'Database': 'Journal quality filter', 'Date searched': '2026-09-26', 'Fields': 'Journal ISSN / title',
         'Search string / filter': 'OpenAlex-only records kept only if the journal is in the SCImago Journal Rank '
                                   '2025 list (Scopus-indexed); journals without an SJR quartile excluded (E9)',
         'Records': ''},
    ])


def screening_sheet():
    es = pd.read_excel(BASE / 'corpus' / 'eligibility_review.xlsx', sheet_name='Eligibility Search2')
    es = es.rename(columns={'rid': 'Record ID', 'P_ID': 'Study ID (if included)', 'database': 'Database',
                            'year': 'Year', 'title': 'Title', 'source': 'Journal', 'sjr_quartile': 'SJR quartile',
                            'doi': 'DOI', 'ta_decision': 'Title/abstract decision', 'ta_code': 'Title/abstract code',
                            'ta_decided_by': 'Decided by', 'ft_decision': 'Full-text decision',
                            'ft_code': 'Full-text code', 'ft_note': 'Full-text note'})
    es['Full-text decision'] = es['Full-text decision'].replace({'pending': 'not retrieved'})
    es['Full-text note'] = es['Full-text note'].replace({'full text not yet retrieved': 'full text not retrieved'})
    es['Decided by'] = es['Decided by'].replace({'Search 1': 'Earlier search (same criteria)',
                                                 'AI (two passes)': 'Two AI passes in agreement',
                                                 'Author': 'Authors'})
    return es


def themes_sheet():
    tm = pd.read_csv(R2 / 'theme_map.csv')
    top = dict(pd.read_csv(R2 / 'bertopic_topics.csv')[['Topic', 'Top_12_words']].values)
    tm['Top 12 words'] = tm.Topic.map(top)
    return tm[['Theme', 'Topic', 'Count', 'N_papers', 'Top 12 words']].rename(
        columns={'Count': 'Sentences', 'N_papers': 'Articles'}).sort_values(['Theme', 'Sentences'], ascending=[True, False])


def vos_sheet():
    m = pd.read_csv(R2 / 'mapfile.txt', sep='\t', encoding='utf-8-sig')
    m.columns = ['id', 'Keyword', 'x', 'y', 'Cluster', 'Links', 'Total link strength', 'Occurrences', 'Avg. publication year']
    return m.drop(columns=['id', 'x', 'y']).sort_values(['Cluster', 'Occurrences'], ascending=[True, False])


def readme():
    return pd.DataFrame({'Sheet': ['S1 Search strategy', 'S2 Eligibility rules', 'S3 Screening log', 'S4 Topics to themes',
                                   'S5 Data extraction', 'S6 Keyword clusters'],
                         'Contents': [
                             'Exact search strings and filters for Scopus and OpenAlex, dates, and record counts',
                             'Exclusion codes and the four decision rules applied during screening',
                             'All records after deduplication, with title/abstract and full-text decisions and codes '
                             '(abstracts not reproduced)',
                             'The 63 BERTopic topics, their size and top words, and the theme each was grouped into '
                             '(methodological topics are listed but not synthesised)',
                             'The eight extracted fields and key finding for each of the 98 included articles',
                             'VOSviewer keywords (minimum 2 occurrences, largest connected set), clusters, and '
                             'average publication year']})


def to_docx(txt, out):
    md = txt.read_text(encoding='utf-8').split('\n---')[0]
    subprocess.run(['pandoc', '-f', 'markdown+hard_line_breaks', '-o', str(out),
                    '--reference-doc', str(MS / 'reference_style.docx')], input=md, text=True, check=True,
                   encoding='utf-8')


def main():
    DEST.mkdir(exist_ok=True)
    rules = pd.DataFrame(CODES, columns=['Code / rule', 'Definition'])
    rules = pd.concat([rules, pd.DataFrame(RULES, columns=['Code / rule', 'Definition'])], ignore_index=True)
    sheets = {'README': readme(), 'S1 Search strategy': search_sheet(), 'S2 Eligibility rules': rules,
              'S3 Screening log': screening_sheet(), 'S4 Topics to themes': themes_sheet(),
              'S5 Data extraction': pd.read_csv(R2 / 'table3_extraction_full.csv'), 'S6 Keyword clusters': vos_sheet()}
    with pd.ExcelWriter(DEST / 'Additional_file_1.xlsx') as w:
        for name, df in sheets.items():
            df.to_excel(w, sheet_name=name, index=False)

    for src, dst in [('manuscript_FI_blind.docx', 'Manuscript_blind.docx'), ('manuscript_FI.docx', 'Manuscript_full.docx')]:
        shutil.copy2(MS / src, DEST / dst)
    to_docx(MS / 'title_page.txt', DEST / 'Title_page.docx')
    to_docx(MS / 'cover_letter.txt', DEST / 'Cover_letter.docx')
    for src, dst in [('Figure1_PRISMA.png', 'Figure1.png'), ('Figure2_bertopic_themes.png', 'Figure2.png'),
                     ('VOS_network.png', 'Figure3.png'), ('VOS_overlay.png', 'Figure4.png')]:
        shutil.copy2(R2 / src, DEST / dst)
    shutil.copy2(MS / 'submission_checklist.txt', DEST / 'submission_checklist.txt')
    subprocess.run(['pandoc', str(MS / 'prisma_checklist.md'), '-o', str(DEST / 'PRISMA_2020_checklist.docx'),
                    '--reference-doc', str(MS / 'reference_default.docx')], check=True)

    for name, df in sheets.items():
        print(f'{name}: {len(df)} rows')
    print('Folder:', sorted(p.name for p in DEST.iterdir()))


if __name__ == '__main__':
    main()
