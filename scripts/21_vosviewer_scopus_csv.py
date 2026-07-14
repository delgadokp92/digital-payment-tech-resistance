"""
Filter mainsearch_scopus.csv to YES papers only.
Output: results/vosviewer_scopus_yes.csv
→ Load in VOSviewer via the Scopus tab.
"""
import sys, pandas as pd
from pathlib import Path

sys.stdout.reconfigure(encoding='utf-8')

BASE = Path(r"D:\Research & Publications\review_DigPay-techResistance")
XLSX = BASE / 'corpus' / 'eligibility_review.xlsx'
RAW  = BASE / 'corpus' / 'raw' / 'mainsearch_scopus.csv'
OUT  = BASE / 'results' / 'vosviewer_scopus_yes.csv'

def norm(t):
    return str(t or '').lower().strip()

# YES titles from Eligibility sheet
df_el = pd.read_excel(XLSX, sheet_name='Eligibility')
yes_titles = set(df_el[df_el['eligible'].str.lower() == 'yes']['title'].apply(norm))

# Filter Scopus CSV
df_sc = pd.read_csv(RAW)
df_sc['_norm'] = df_sc['Title'].apply(norm)
df_yes = df_sc[df_sc['_norm'].isin(yes_titles)].drop(columns=['_norm'])

df_yes.to_csv(OUT, index=False, encoding='utf-8-sig')

print(f"YES papers found in Scopus export: {len(df_yes)}")
print(f"Saved: {OUT.name}")
print()

# Show keyword coverage
has_kw = df_yes['Author Keywords'].notna() & (df_yes['Author Keywords'].str.strip() != '')
print(f"Papers with Author Keywords: {has_kw.sum()} / {len(df_yes)}")
print()

# Top keywords
from collections import Counter
kws = []
for v in df_yes['Author Keywords'].dropna():
    kws.extend([k.strip().lower() for k in v.split(';') if k.strip()])
freq = Counter(kws)
print("Top 15 keywords:")
for kw, n in freq.most_common(15):
    print(f"  {n:3d}  {kw}")
