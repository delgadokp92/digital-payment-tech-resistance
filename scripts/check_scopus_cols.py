import sys, pandas as pd
sys.stdout.reconfigure(encoding='utf-8')
df = pd.read_csv(r"D:\Research & Publications\review_DigPay-techResistance\corpus\raw\mainsearch_scopus.csv", nrows=3)
print('Columns:')
for c in df.columns:
    print(' ', repr(c))
