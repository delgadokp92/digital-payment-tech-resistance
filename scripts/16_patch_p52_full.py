"""
Full patch for P52 from PDF reading.
Teo, Fraunholz & Unnithan (2005), ICMB'05 — qualitative merchant interviews, Australia.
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
CLEAR = PatternFill(fill_type=None)

PATCHES = {
    'Theory Framework':    'N/A (exploratory; Mobey Forum inhibitors/facilitators typology; no named behavioral theory)',
    'Method':              'Qualitative (business interviews; merchant case categorisation)',
    'Sample Size':         'N/A (qualitative; N not reported; unspecified number of merchant interviews)',
    'Resistance Drivers':  'Cost barrier; Trust/distrust (security concerns); Usage barrier/complexity; Infrastructure barrier (telecom monopoly); Value barrier',
    'Key Finding':         (
        'Three merchant categories identified: unaware/uninterested; trialled/abandoned; successful/continuing. '
        'Key inhibitors: high set-up and ongoing costs, telecom monopoly (Telstra only), security concerns, low consumer awareness. '
        'NOTE: Study conducted from merchant viewpoint; customer feedback is secondary/reported by merchants.'
    ),
    'Manual Check Notes':  (
        '[P52] Qualitative merchant interview study. Primary perspective is SUPPLY-SIDE (merchants), '
        'not consumer. Included because inhibitors discussion maps to consumer resistance context '
        '(cost, trust, awareness barriers). N not reported in paper. 2005 pre-IRT era.'
    ),
}

for row in range(2, ws.max_row + 1):
    if str(ws.cell(row=row, column=xh['ID']).value or '').strip() != 'P52':
        continue
    for field, val in PATCHES.items():
        if field in xh:
            ws.cell(row=row, column=xh[field]).value = val
            ws.cell(row=row, column=xh[field]).fill  = CLEAR
    print('P52 fully patched.')
    break

wb.save(XLSX)
print('Saved.')
