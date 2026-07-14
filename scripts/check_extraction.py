import pandas as pd, sys
sys.stdout.reconfigure(encoding='utf-8')
df = pd.read_excel('corpus/eligibility_review.xlsx', sheet_name='Data Extraction')
for i, r in df.iterrows():
    pid   = str(r['ID'])
    yr    = str(r['Year'])
    title = str(r['Title'])[:55]
    th    = str(r['Theory Framework'])
    co    = str(r['Country Context'])
    me    = str(r['Method'])
    n     = str(r['Sample Size'])
    pay   = str(r['Payment Type'])
    rt    = str(r['Resistance Type'])
    drv   = str(r['Resistance Drivers'])[:80]
    print(f"{pid} [{yr}] {title}")
    print(f"  Theory   : {th}")
    print(f"  Country  : {co}")
    print(f"  Method   : {me}")
    print(f"  N        : {n}")
    print(f"  Payment  : {pay}")
    print(f"  Res.Type : {rt}")
    print(f"  Drivers  : {drv}")
    print()
