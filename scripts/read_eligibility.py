import pandas as pd
import sys
sys.stdout.reconfigure(encoding='utf-8')

df = pd.read_excel('corpus/eligibility_review.xlsx', sheet_name='Eligibility')

eligible_col = 'eligible'
excl_col = 'exclusion_reason'

filled = df[df[eligible_col].notna() & (df[eligible_col].astype(str).str.strip() != '')]
empty = df[~(df[eligible_col].notna() & (df[eligible_col].astype(str).str.strip() != ''))]

print(f"User-filled: {len(filled)}")
print(f"Still empty: {len(empty)}")
print()
print("=== USER-FILLED ROWS ===")
for _, r in filled.iterrows():
    title = str(r['title'])[:80]
    elig = str(r[eligible_col])
    excl = str(r[excl_col])
    year = str(r['year'])
    print(f"[{elig}] excl={excl} | {year} | {title}")

print()
print("=== STILL TO REVIEW ===")
for _, r in empty.iterrows():
    title = str(r['title'])[:80]
    year = str(r['year'])
    abstract = str(r['abstract'])[:200]
    print(f"{year} | {title}")
    print(f"  ABSTRACT: {abstract}")
    print()
