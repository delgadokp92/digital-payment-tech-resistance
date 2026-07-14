"""
Final patch — fills all remaining nan Sample Size cells,
updates P39 method, corrects P48 country,
and flags P47/P48 as possible E6 (Procedia conference papers).
"""
from openpyxl import load_workbook
from pathlib import Path

XLSX = Path(r"D:\Research & Publications\review_DigPay-techResistance\corpus\eligibility_review.xlsx")
wb   = load_workbook(XLSX)
ws   = wb['Data Extraction']

headers  = {cell.value: cell.column for cell in ws[1]}
ID_COL   = headers['ID']
METHOD   = headers['Method']
N_COL    = headers['Sample Size']
COUNTRY  = headers['Country Context']
NOTE_COL = headers['Manual Check Notes']

CORRECTIONS = {
    # Qualitative / conceptual papers — no survey N
    'P07': {'Sample Size': 'N/A (conceptual/review)'},
    'P11': {'Sample Size': 'N/A (qualitative)'},
    'P12': {'Sample Size': 'N/A (qualitative/ISM expert panel)'},
    'P21': {'Sample Size': 'N/A (qualitative)'},
    'P24': {'Sample Size': 'N/A (qualitative/landscape analysis)'},
    'P32': {'Sample Size': 'N/A (qualitative)'},
    'P43': {'Sample Size': 'N/A (qualitative/conceptual)'},
    'P48': {'Sample Size': 'N/A (qualitative; ~10 interviewees)'},

    # Netnographic / NLP — comment/post counts
    'P38': {'Sample Size': '~1,000 (social media comments, netnographic)'},
    'P47': {'Sample Size': '1,128 (TikTok comments, NLP analysis)'},

    # Survey papers with N now confirmed from PDFs
    'P31': {'Sample Size': 120},
    'P39': {
        'Sample Size': 101,   # pilot/reliability validation sample
        'Method': 'Conceptual; Expert validation; Pilot survey',
        # P39 proposes hypotheses + expert panel (7 experts) + pilot n=101; no full SEM reported
    },

    # P29 macro data — not a survey
    'P29': {'Sample Size': 'N/A (secondary macro data, country-level regression, CEE)'},

    # P48 country correction: Finland, not USA
    'P48': {
        'Sample Size': 'N/A (qualitative; ~10 interviewees)',
        'Country Context': 'Finland',
    },

    # P47/P48 flagged as possible E6 — Procedia conference papers
    'P47': {
        'Sample Size': '1,128 (TikTok comments, NLP analysis)',
        'Manual Check Notes': (
            '[NEW — ScienceDirect] [REVIEW FLAG E6?] '
            'Published in Procedia Computer Science 269 (ICCSCI 2025 conference proceedings) — '
            'may qualify as E6 (conference paper) per our exclusion criteria. User to decide.'
        ),
    },
}

# Separate handling for P48 note (two entries would conflict)
P48_NOTE = (
    '[NEW — ScienceDirect] [REVIEW FLAG E6?] '
    'Published in Procedia Computer Science 181 (CENTERIS 2020 conference proceedings) — '
    'may qualify as E6 per our exclusion criteria. Also: country corrected to Finland '
    '(Arcada University Helsinki; confirmed "The Finnish market, where this study was conducted"). '
    'User to decide on E6 status.'
)

COL_MAP = {
    'Method':            METHOD,
    'Sample Size':       N_COL,
    'Country Context':   COUNTRY,
    'Manual Check Notes': NOTE_COL,
}

changes = []
for row_idx in range(2, ws.max_row + 1):
    pid = str(ws.cell(row=row_idx, column=ID_COL).value or '').strip()

    # Special handling for P48 note
    if pid == 'P48':
        old_note = ws.cell(row=row_idx, column=NOTE_COL).value
        ws.cell(row=row_idx, column=NOTE_COL).value = P48_NOTE
        changes.append(('P48', 'Manual Check Notes', str(old_note)[:55], P48_NOTE[:55]))

    if pid not in CORRECTIONS:
        continue
    for field, new_val in CORRECTIONS[pid].items():
        col = COL_MAP.get(field)
        if col is None:
            continue
        old_val = ws.cell(row=row_idx, column=col).value
        ws.cell(row=row_idx, column=col).value = new_val
        changes.append((pid, field, str(old_val)[:55], str(new_val)[:55]))

wb.save(XLSX)
print(f"Saved. {len(changes)} cells updated.\n")
for pid, field, old, new in changes:
    print(f"{pid:<5} {field:<25} '{old}'  ->  '{new[:50]}'")
