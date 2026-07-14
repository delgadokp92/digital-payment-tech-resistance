"""
Export Table 1 (data extraction) as a clean CSV for the manuscript appendix.
Columns: ID, Authors/Year, Title, Theory, Country, Method, N, Payment Type,
         Resistance Drivers, Key Finding
"""
import sys, pandas as pd
from pathlib import Path

sys.stdout.reconfigure(encoding='utf-8')

BASE = Path(r"D:\Research & Publications\review_DigPay-techResistance")
XLSX = BASE / 'corpus' / 'eligibility_review.xlsx'
OUT  = BASE / 'results' / 'table1_data_extraction.csv'

df_ex = pd.read_excel(XLSX, sheet_name='Data Extraction')
df_el = pd.read_excel(XLSX, sheet_name='Eligibility')

# Build author-year from eligibility sheet
df_el['_norm'] = df_el['title'].str.lower().str.strip()
df_ex['_norm'] = df_ex['Title'].str.lower().str.strip()

def first_author_year(authors, year):
    authors = str(authors or '')
    year = str(year or '')
    if not authors or authors == 'nan':
        return year
    # Take first surname only
    first = authors.split(',')[0].strip().split()[-1]
    return f"{first} et al. ({year})" if ',' in str(authors) else f"{first} ({year})"

el_map = {}
for _, row in df_el.iterrows():
    el_map[row['_norm']] = {
        'authors': str(row.get('authors', '')),
        'year':    str(row.get('year', '')),
    }

rows = []
for _, row in df_ex.iterrows():
    pid  = str(row.get('ID', '')).strip()
    if not pid or pid == 'nan':
        continue
    nt   = row['_norm']
    meta = el_map.get(nt, {})
    auth_year = first_author_year(meta.get('authors',''), meta.get('year',''))

    rows.append({
        'ID':               pid,
        'Reference':        auth_year,
        'Title':            str(row.get('Title', '')),
        'Theory/Framework': str(row.get('Theory Framework', '')),
        'Country/Context':  str(row.get('Country Context', row.get('Country/Context', ''))),
        'Method':           str(row.get('Method', '')),
        'Sample Size':      str(row.get('Sample Size', '')),
        'Payment Type':     str(row.get('Payment Type', '')),
        'Resistance Drivers': str(row.get('Resistance Drivers', '')),
        'Key Finding':      str(row.get('Key Finding', '')),
    })

df_out = pd.DataFrame(rows)

# Clean up 'nan' strings
df_out = df_out.replace('nan', '')

df_out.to_csv(OUT, index=False, encoding='utf-8-sig')
print(f"Table 1 exported: {len(df_out)} rows")
print(f"Saved: {OUT.name}")
print()
print("Column check (non-empty counts):")
for col in df_out.columns:
    filled = (df_out[col] != '').sum()
    print(f"  {col:<25} {filled}/{len(df_out)}")
