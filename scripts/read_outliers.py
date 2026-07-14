import sys, pandas as pd
sys.stdout.reconfigure(encoding='utf-8')
df = pd.read_csv('results/bertopic_doc_topics.csv')
untagged_neg1 = df[
    (df['Topic'] == -1) &
    (df['Manual Determined Theme'].isna() | (df['Manual Determined Theme'].astype(str).str.strip() == ''))
].copy()
print(f'Untagged -1 rows: {len(untagged_neg1)}\n')
for i, (idx, row) in enumerate(untagged_neg1.iterrows()):
    pid = str(row['Paper_ID'])
    sent = str(row['Sentence'])[:300]
    print(f'[{i+1:02d}] row={idx} | {pid}')
    print(f'     {sent}')
    print()
