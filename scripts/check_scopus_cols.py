import sys, pandas as pd
from pathlib import Path
sys.stdout.reconfigure(encoding='utf-8')
df = pd.read_csv((Path(__file__).resolve().parent.parent / "corpus" / "raw" / "mainsearch_scopus.csv"), nrows=3)
print('Columns:')
for c in df.columns:
    print(' ', repr(c))
