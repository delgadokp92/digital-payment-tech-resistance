import pandas as pd
from openpyxl import load_workbook
from pathlib import Path

XLSX = (Path(__file__).resolve().parent.parent / "corpus" / "eligibility_review.xlsx")
df = pd.read_excel(XLSX, sheet_name="Eligibility")
df["eligible"]         = df["eligible"].astype(object)
df["exclusion_reason"] = df["exclusion_reason"].astype(object)
df["notes"]            = df["notes"].astype(object)

PATCHES = [
    ("barrier-breakers",                "yes",  ""),
    ("young generation",                "no",   "E1"),
    ("discontinuance intention",        "yes",  ""),
    ("farmers",                         "no",   "E3"),
    ("ghana",                           "no",   "E4"),
    ("retailers",                       "no",   "E3"),
    ("u.s. consumers",                  "no",   "E1"),
    ("on the edge: bank customers",     "yes",  ""),
    ("barriers to bank customers",      "yes",  ""),
]

updated = 0
for idx, row in df.iterrows():
    already = str(row["eligible"]).strip().lower() in ["yes", "no"]
    if already:
        continue
    title = str(row["title"]).lower()
    for partial, elig, excl in PATCHES:
        if partial in title:
            df.at[idx, "eligible"] = elig
            df.at[idx, "exclusion_reason"] = excl
            updated += 1
            break

wb = load_workbook(XLSX)
ws = wb["Eligibility"]
headers = {cell.value: cell.column for cell in ws[1]}
elig_col  = headers["eligible"]
excl_col  = headers["exclusion_reason"]

for i, (_, row) in enumerate(df.iterrows(), start=2):
    ws.cell(row=i, column=elig_col).value = row["eligible"]  if pd.notna(row["eligible"])  else ""
    ws.cell(row=i, column=excl_col).value = row["exclusion_reason"] if pd.notna(row["exclusion_reason"]) else ""

wb.save(XLSX)

yes_total = (df["eligible"].astype(str).str.lower() == "yes").sum()
no_total  = (df["eligible"].astype(str).str.lower() == "no").sum()
unfilled  = df[~df["eligible"].astype(str).str.lower().isin(["yes","no"])].shape[0]
print(f"Patched : {updated}")
print(f"YES     : {yes_total}")
print(f"NO      : {no_total}")
print(f"Unfilled: {unfilled}")
