"""Debug why P50-P56 don't match IEEE BibTeX entries."""
import sys, re, pandas as pd
from pathlib import Path
sys.stdout.reconfigure(encoding='utf-8')

BASE = Path(r"D:\Research & Publications\review_DigPay-techResistance")
XLSX = BASE / 'corpus' / 'eligibility_review.xlsx'
RAW  = BASE / 'corpus' / 'raw'

def norm_title(t):
    t = str(t or '').lower().strip()
    t = re.sub(r'[^\w\s]', ' ', t)
    return re.sub(r'\s+', ' ', t).strip()

# Get P50-P56 titles from Data Extraction
df_ex = pd.read_excel(XLSX, sheet_name='Data Extraction')
targets = df_ex[df_ex['ID'].isin([f'P{i}' for i in range(50, 57)])][['ID', 'Title']].copy()
targets['_norm'] = targets['Title'].apply(norm_title)
print("=== Target titles (P50-P56) ===")
for _, r in targets.iterrows():
    print(f"  {r['ID']}: {r['Title'][:80]}")
    print(f"       norm: {r['_norm'][:80]}")
    print()

# Parse IEEE BibTeX and print all titles
print("=== IEEE BibTeX titles ===")
for bib_file in sorted(RAW.glob('mainsearch_ieee_part*.bib')):
    txt = bib_file.read_text(encoding='utf-8', errors='replace')
    entries = re.split(r'(?=@\w+\{)', txt)
    for entry in entries:
        title_m = re.search(r'title\s*=\s*[{"](.+?)[}"]\s*,', entry, re.S | re.I)
        if not title_m:
            continue
        raw_title = title_m.group(1).strip()
        nt = norm_title(raw_title)
        # Check if this is one of our targets (loose match)
        for _, trow in targets.iterrows():
            target_norm = trow['_norm']
            # Check for partial overlap (first 30 chars)
            if target_norm[:30] in nt or nt[:30] in target_norm:
                print(f"  MATCH CANDIDATE {trow['ID']}:")
                print(f"    BibTeX: {raw_title[:80]}")
                print(f"    Target: {trow['Title'][:80]}")
                kw_m = re.search(r'keywords\s*=\s*[{"](.+?)[}"]\s*[,\n]', entry, re.S | re.I)
                print(f"    Keywords: {kw_m.group(1)[:80] if kw_m else 'NONE'}")
                print()
