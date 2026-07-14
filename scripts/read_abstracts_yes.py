import pandas as pd, sys
sys.stdout.reconfigure(encoding='utf-8')
elig = pd.read_excel('corpus/eligibility_review.xlsx', sheet_name='Eligibility')
yes  = elig[elig['eligible'].astype(str).str.lower() == 'yes'].reset_index(drop=True)
ext  = pd.read_excel('corpus/eligibility_review.xlsx', sheet_name='Data Extraction')

# Show papers with known issues - full abstracts
TARGETS = ['P06','P07','P08','P10','P13','P14','P16','P17',
           'P19','P20','P21','P23','P24','P25','P26','P27',
           'P29','P34','P35','P38','P39','P40','P41','P44']

for pid in TARGETS:
    row = ext[ext['ID'] == pid]
    if row.empty:
        continue
    title = str(row.iloc[0]['Title'])[:70]
    yr    = str(row.iloc[0]['Year'])
    # find abstract in eligibility sheet by title match
    import re
    def norm(s): return re.sub(r'[^a-z0-9]','',str(s).lower())
    nt = norm(title)
    ab_row = elig[elig['title'].apply(lambda x: norm(str(x)[:70])) == nt]
    ab = str(ab_row.iloc[0]['abstract']) if not ab_row.empty else '[not found]'
    print(f"\n{pid} [{yr}] {title}")
    print(f"ABSTRACT: {ab}")
