import pandas as pd, sys
sys.stdout.reconfigure(encoding='utf-8')
df = pd.read_excel('corpus/eligibility_review.xlsx', sheet_name='Data Extraction')
print("=== Remaining [CHECK] cells ===")
found = False
for _, r in df.iterrows():
    for col in df.columns:
        val = str(r[col])
        if '[CHECK]' in val or val.strip() == 'nan':
            pid = str(r['ID'])
            # skip nan in Notes column (expected)
            if col == 'Manual Check Notes' and val.strip() == 'nan':
                continue
            print(f"  {pid:<5} {col:<25} = {val[:80]}")
            found = True
if not found:
    print("  None — all fields filled.")

print("\n=== Sample size summary ===")
print(f"{'ID':<5} {'N'}")
for _, r in df.iterrows():
    print(f"  {str(r['ID']):<5} {str(r['Sample Size'])[:60]}")
