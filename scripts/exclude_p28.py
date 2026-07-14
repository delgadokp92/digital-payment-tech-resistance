import pandas as pd
from openpyxl import load_workbook
from pathlib import Path

XLSX = Path(r"D:\Research & Publications\review_DigPay-techResistance\corpus\eligibility_review.xlsx")

wb = load_workbook(XLSX)

# ── 1. Update Eligibility sheet ───────────────────────────────────────────────
ws_elig = wb['Eligibility']
headers = {cell.value: cell.column for cell in ws_elig[1]}
title_col = headers['title']
elig_col  = headers['eligible']
excl_col  = headers['exclusion_reason']
notes_col = headers.get('notes')

TARGET = 'the rise of mobile wallets in india'
for row in range(2, ws_elig.max_row + 1):
    t = str(ws_elig.cell(row=row, column=title_col).value or '').lower()
    if TARGET in t:
        ws_elig.cell(row=row, column=elig_col).value  = 'no'
        ws_elig.cell(row=row, column=excl_col).value  = 'E8'
        if notes_col:
            ws_elig.cell(row=row, column=notes_col).value = 'E8 — OA metadata incorrect; full text inaccessible'
        print(f"Eligibility updated: no / E8 (row {row})")
        break

# ── 2. Flag in Data Extraction sheet ─────────────────────────────────────────
ws_ext = wb['Data Extraction']
ext_headers = {cell.value: cell.column for cell in ws_ext[1]}
id_col    = ext_headers.get('ID')
title_col2 = ext_headers.get('Title')
notes_col2 = ext_headers.get('Manual Check Notes')

for row in range(2, ws_ext.max_row + 1):
    pid = str(ws_ext.cell(row=row, column=id_col).value or '')
    if pid.strip() == 'P28':
        if notes_col2:
            ws_ext.cell(row=row, column=notes_col2).value = 'EXCLUDED — E8: OA metadata incorrect, full text inaccessible. Remove from analysis.'
        print(f"Data Extraction flagged: P28 (row {row})")
        break

wb.save(XLSX)

# ── 3. Report updated counts ──────────────────────────────────────────────────
df = pd.read_excel(XLSX, sheet_name='Eligibility')
yes = (df['eligible'].astype(str).str.lower() == 'yes').sum()
e8  = (df['exclusion_reason'].astype(str) == 'E8').sum()
print(f"\nFinal eligible corpus : {yes} papers")
print(f"E8 exclusions         : {e8} papers (OA metadata mismatch)")
