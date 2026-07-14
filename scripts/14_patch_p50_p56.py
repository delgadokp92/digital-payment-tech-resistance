"""
Patch [CHECK] fields in Data Extraction sheet for P50-P56, based on PDF reading.
P52 (Australia 2005) has no PDF yet — fields left as [CHECK].
"""
import sys
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
from pathlib import Path

sys.stdout.reconfigure(encoding='utf-8')

XLSX = Path(r"D:\Research & Publications\review_DigPay-techResistance\corpus\eligibility_review.xlsx")
wb   = load_workbook(XLSX)
ws   = wb['Data Extraction']

xh = {c.value: c.column for c in ws[1]}
YELLOW = PatternFill(start_color='FFFF00', end_color='FFFF00', fill_type='solid')
CLEAR  = PatternFill(fill_type=None)

# field_name -> column
C_THEORY   = xh.get('Theory Framework')
C_COUNTRY  = xh.get('Country Context')
C_METHOD   = xh.get('Method')
C_N        = xh.get('Sample Size')
C_ID       = xh.get('ID')
C_NOTES    = xh.get('Manual Check Notes')

# PID -> {field: value}
PATCHES = {
    'P50': {
        'Theory Framework': 'MCDM (Best-Worst Method/BWM); no behavioral theory',
        'Country Context':  'India',
        'Sample Size':      '13 (expert panel)',
    },
    'P51': {
        'Country Context': 'Indonesia (Bandung City)',
        'Method':          'Survey/SEM',
    },
    'P53': {
        'Country Context': 'China',
        'Method':          'Survey/Regression (linear regression; SPSS)',
        'Sample Size':     '220',
    },
    'P54': {
        'Theory Framework': 'N/A (exploratory; factor analysis; no named behavioral theory)',
        'Country Context':  'India (Nagpur)',
        'Sample Size':      '108',
    },
    'P55': {
        'Theory Framework': 'TAM (referenced, not primary framework); no named resistance theory',
        'Country Context':  'Peru (Lima)',
        'Method':           'Survey/Correlation (Pearson r; stratified sampling)',
        'Sample Size':      '80',
    },
    'P56': {
        'Theory Framework': 'N/A (BERTopic/NLP; no behavioral theory)',
        'Country Context':  'Indonesia (Bandung)',
        'Sample Size':      '71,942 (Play Store reviews, after filtering)',
    },
}

FIELD_COL = {
    'Theory Framework': C_THEORY,
    'Country Context':  C_COUNTRY,
    'Method':           C_METHOD,
    'Sample Size':      C_N,
}

changes = []
for row in range(2, ws.max_row + 1):
    pid = str(ws.cell(row=row, column=C_ID).value or '').strip()
    if pid not in PATCHES:
        continue
    for field, val in PATCHES[pid].items():
        col = FIELD_COL.get(field)
        if col is None:
            continue
        old = str(ws.cell(row=row, column=col).value or '')
        ws.cell(row=row, column=col).value = val
        ws.cell(row=row, column=col).fill = CLEAR
        changes.append((pid, field, old[:30], val[:60]))

    # Update notes
    if C_NOTES:
        ws.cell(row=row, column=C_NOTES).value = (
            '[NEW — IEEE re-screened] Fields patched from PDF reading. '
            + ('P52: no PDF, all fields still [CHECK].' if pid == 'P52' else 'Verified from PDF.')
        )

wb.save(XLSX)

print(f'Patched {len(changes)} cells:\n')
for pid, field, old, new in changes:
    print(f'  {pid} | {field:<22} | "{old}" -> "{new}"')

print('\nNote: P52 (Australia 2005) has no PDF — all [CHECK] fields unchanged.')
print('Done. Open eligibility_review.xlsx to verify.')
