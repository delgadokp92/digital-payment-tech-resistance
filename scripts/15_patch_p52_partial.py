"""
Partial patch for P52: fill Country Context and Payment Type from title.
Theory Framework, Method, Sample Size require the PDF (not yet available).
"""
import sys
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
from pathlib import Path

sys.stdout.reconfigure(encoding='utf-8')

XLSX = Path(r"D:\Research & Publications\review_DigPay-techResistance\corpus\eligibility_review.xlsx")
wb   = load_workbook(XLSX)
ws   = wb['Data Extraction']
xh   = {c.value: c.column for c in ws[1]}

CLEAR  = PatternFill(fill_type=None)
YELLOW = PatternFill(start_color='FFFF00', end_color='FFFF00', fill_type='solid')

for row in range(2, ws.max_row + 1):
    if str(ws.cell(row=row, column=xh['ID']).value or '').strip() != 'P52':
        continue

    # Determinable from title / abstract
    ws.cell(row=row, column=xh['Country Context']).value = 'Australia'
    ws.cell(row=row, column=xh['Country Context']).fill  = CLEAR
    ws.cell(row=row, column=xh['Payment Type']).value = 'Mobile payment'
    ws.cell(row=row, column=xh['Payment Type']).fill  = CLEAR

    # Flag remaining as needing PDF (keep yellow)
    for field in ('Theory Framework', 'Method', 'Sample Size'):
        ws.cell(row=row, column=xh[field]).value = '[CHECK — needs PDF (2005 ICMB paper; not downloaded)]'
        ws.cell(row=row, column=xh[field]).fill  = YELLOW

    ws.cell(row=row, column=xh['Manual Check Notes']).value = (
        '[P52] Country/PaymentType filled from title. '
        'Theory/Method/N need PDF: Teo, Fraunholz & Unnithan (2005), ICMB05. '
        'Likely exploratory/qualitative given "pioneering study" framing; pre-IRT era.'
    )
    print('P52 patched: Country=Australia, PaymentType=Mobile payment')
    print('Still [CHECK]: Theory Framework, Method, Sample Size — PDF needed')
    break

wb.save(XLSX)
print('Saved.')
