"""
Correct over-coding of 'Age/generational barrier' in the Resistance Drivers field (P01–P56).

The Search 1 auto-extraction added this driver to 38 of 56 papers. A full-text check (age-related term
counts, then reading each passage) found that only six still-included papers study or report age as a
barrier; in the rest, age appears only in sample descriptions or the literature review.

Edits corpus/eligibility_review.xlsx (Data Extraction) in place and appends a note to Manual Check Notes.
Idempotent: rerunning makes no further changes.
"""

import sys
from pathlib import Path
import openpyxl

sys.stdout.reconfigure(encoding='utf-8')

BASE = Path(Path(__file__).resolve().parent.parent)
XLSX = BASE / 'corpus' / 'eligibility_review.xlsx'
AGE  = 'Age/generational barrier'
KEEP = {'P12', 'P15', 'P35', 'P39', 'P41', 'P49'}   # age studied / reported as a barrier
NOTE = 'Age driver re-checked against full text (script 36).'


def main():
    wb = openpyxl.load_workbook(XLSX)
    ws = wb['Data Extraction']
    hdr = [c.value for c in ws[1]]
    c_id, c_drv, c_note = hdr.index('ID') + 1, hdr.index('Resistance Drivers') + 1, hdr.index('Manual Check Notes') + 1
    c_s2 = hdr.index('Search 2 status') + 1
    removed, added = [], []
    for i in range(2, ws.max_row + 1):
        pid = ws.cell(i, c_id).value
        if not (isinstance(pid, str) and pid[1:].isdigit() and int(pid[1:]) <= 56):
            continue
        if not str(ws.cell(i, c_s2).value or '').startswith('included'):   # only papers checked in full text
            continue
        drivers = [d.strip() for d in str(ws.cell(i, c_drv).value or '').split(';') if d.strip()]
        new = [d for d in drivers if d != AGE] if pid not in KEEP else drivers + ([AGE] if AGE not in drivers else [])
        if new != drivers:
            ws.cell(i, c_drv, '; '.join(new))
            note = ws.cell(i, c_note).value
            ws.cell(i, c_note, f'{note}. {NOTE}' if note else NOTE)
            (added if len(new) > len(drivers) else removed).append(pid)
    wb.save(XLSX)
    print(f'Removed from {len(removed)}: {removed}')
    print(f'Added to {len(added)}: {added}')


if __name__ == '__main__':
    main()
