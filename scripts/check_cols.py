import sys, pandas as pd
from pathlib import Path
sys.stdout.reconfigure(encoding='utf-8')
df = pd.read_excel((Path(__file__).resolve().parent.parent / "corpus" / "eligibility_review.xlsx"),
                   sheet_name='Eligibility', nrows=5)
print('Columns:', df.columns.tolist())
print()
# Show keyword-related columns for first few YES rows
kw_cols = [c for c in df.columns if 'key' in c.lower() or 'keyword' in c.lower()]
print('Keyword cols:', kw_cols)
