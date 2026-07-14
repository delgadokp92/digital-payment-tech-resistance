"""
Print abstracts of all papers now marked YES that were re-screened from E6,
so we can do a proper manual content assessment.
"""
import sys
from openpyxl import load_workbook
from pathlib import Path

sys.stdout.reconfigure(encoding='utf-8')

XLSX = Path(r"D:\Research & Publications\review_DigPay-techResistance\corpus\eligibility_review.xlsx")
wb   = load_workbook(XLSX)
ws   = wb['Eligibility']

eh = {c.value: c.column for c in ws[1]}
COL_TITLE  = eh['title']
COL_ELIG   = eh['eligible']
COL_EXCL   = eh['exclusion_reason']
COL_NOTES  = eh.get('notes')
COL_ABS    = eh.get('abstract')
COL_AUTH   = eh.get('authors')
COL_YEAR   = eh.get('year')

print("=== E6 papers now marked YES — abstract review ===\n")
count = 0
for row in range(2, ws.max_row + 1):
    notes = str(ws.cell(row=row, column=COL_NOTES).value or '')
    elig  = str(ws.cell(row=row, column=COL_ELIG).value or '').lower()
    if '[Re-screened from E6]' not in notes or elig != 'yes':
        continue
    count += 1
    title  = str(ws.cell(row=row, column=COL_TITLE).value or '')
    year   = str(ws.cell(row=row, column=COL_YEAR).value or '') if COL_YEAR else ''
    abstr  = str(ws.cell(row=row, column=COL_ABS).value or '') if COL_ABS else ''
    print(f"[{count:02d}] [{year}] {title}")
    print(f"     ABSTRACT: {abstr[:400]}")
    print()
