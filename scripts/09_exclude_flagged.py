"""
Implement user eligibility decisions for flagged papers.
P24 → E3 (supply-side / health worker recipient perspective)
P45 → E1 (adoption promotion via gamification; resistance secondary)
P47 → E6 (Procedia Computer Science conference proceeding)
"""
from openpyxl import load_workbook
from pathlib import Path

XLSX = Path(r"D:\Research & Publications\review_DigPay-techResistance\corpus\eligibility_review.xlsx")
wb   = load_workbook(XLSX)
ws_e = wb['Eligibility']
ws_x = wb['Data Extraction']

# ── Column indices ─────────────────────────────────────────────────────────────
e_hdr   = {c.value: c.column for c in ws_e[1]}
e_title = e_hdr['title']
e_elig  = e_hdr['eligible']
e_excl  = e_hdr['exclusion_reason']
e_notes = e_hdr.get('notes')

x_hdr   = {c.value: c.column for c in ws_x[1]}
x_id    = x_hdr['ID']
x_notes = x_hdr['Manual Check Notes']

DECISIONS = {
    # title fragment (lowercase) → (new_eligible, exclusion_code, notes, PID in DataExtraction)
    'landscape analysis of enablers and barriers to digital payments to h': (
        'no', 'E3',
        'E3 — payments made TO health workers (recipient/supply-side perspective, not consumer resistance)',
        'P24'
    ),
    'gamified money': (
        'no', 'E1',
        'E1 — primary focus is gamification to PROMOTE adoption (perceived risk is a moderator only, not a primary resistance DV)',
        'P45'
    ),
    'sentiment analysis of tiktok user comments on qris': (
        'no', 'E6',
        'E6 — Procedia Computer Science 269 (ICCSCI 2025 conference proceeding)',
        'P47'
    ),
}

def norm(s):
    return str(s).lower().strip()

updated_elig = []
for row in range(2, ws_e.max_row + 1):
    title = norm(ws_e.cell(row=row, column=e_title).value or '')
    for frag, (new_e, code, note, pid) in DECISIONS.items():
        if frag in title:
            ws_e.cell(row=row, column=e_elig).value  = new_e
            ws_e.cell(row=row, column=e_excl).value  = code
            if e_notes:
                ws_e.cell(row=row, column=e_notes).value = note
            updated_elig.append((pid, code, title[:65]))
            break

# ── Flag in Data Extraction ───────────────────────────────────────────────────
pids_to_flag = {d[3]: (d[1], d[2]) for d in DECISIONS.values()}
for row in range(2, ws_x.max_row + 1):
    pid = str(ws_x.cell(row=row, column=x_id).value or '').strip()
    if pid in pids_to_flag:
        code, note = pids_to_flag[pid]
        ws_x.cell(row=row, column=x_notes).value = f'EXCLUDED — {code}: {note}'

wb.save(XLSX)

# ── Summary ───────────────────────────────────────────────────────────────────
import pandas as pd
df = pd.read_excel(XLSX, sheet_name='Eligibility')
yes_count = (df['eligible'].astype(str).str.lower() == 'yes').sum()

print("Eligibility decisions applied:")
for pid, code, title in updated_elig:
    print(f"  {pid}  ->  {code}  |  {title}")
print(f"\nFinal eligible corpus: {yes_count} papers")
