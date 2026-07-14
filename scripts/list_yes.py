import pandas as pd, sys
sys.stdout.reconfigure(encoding='utf-8')
df = pd.read_excel('corpus/eligibility_review.xlsx', sheet_name='Eligibility')
yes = df[df['eligible'].astype(str).str.lower() == 'yes'].reset_index(drop=True)
print(f'Total YES: {len(yes)}')
for i, r in yes.iterrows():
    yr    = str(r['year'])
    title = str(r['title'])[:80]
    ab    = str(r['abstract'])[:300]
    note  = str(r.get('notes',''))[:60]
    print(f"\n{i+1}. [{yr}] {title}")
    print(f"   NOTE: {note}")
    print(f"   ABS : {ab}")
