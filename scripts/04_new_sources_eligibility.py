"""
Reads IEEE BibTeX (parts 1-4) and ScienceDirect RIS, deduplicates against
the existing corpus, assesses eligibility, and appends new rows to xlsx.
"""
import re, sys
import pandas as pd
from pathlib import Path
from openpyxl import load_workbook

sys.stdout.reconfigure(encoding='utf-8')

BASE = Path(r"D:\Research & Publications\review_DigPay-techResistance")
RAW  = BASE / "corpus" / "raw"
XLSX = BASE / "corpus" / "eligibility_review.xlsx"

# ── 1. Parse IEEE BibTeX (entries may be concatenated without newlines) ───────
def parse_bibtex_all(path):
    text = Path(path).read_text(encoding='utf-8', errors='replace')
    # split on any entry type marker
    blocks = re.split(r'(?=@[A-Z]+\{)', text)
    entries = []
    for block in blocks:
        if not block.strip().startswith('@'):
            continue
        # detect doc type
        type_m = re.match(r'@(\w+)\{', block)
        doc_type = type_m.group(1).upper() if type_m else 'UNKNOWN'
        def field(tag):
            m = re.search(
                rf'\b{tag}\s*=\s*\{{(.*?)\}}\s*[,}}]',
                block, re.IGNORECASE | re.DOTALL)
            if not m:
                m = re.search(
                    rf'\b{tag}\s*=\s*"(.*?)"\s*[,}}]',
                    block, re.IGNORECASE | re.DOTALL)
            return re.sub(r'\s+', ' ', m.group(1)).strip() if m else ''
        title = field('title')
        if not title:
            continue
        doi = field('doi').lower().strip()
        entries.append({
            'title'   : title,
            'authors' : field('author'),
            'year'    : field('year'),
            'source'  : field('journal') or field('booktitle'),
            'doi'     : doi,
            'abstract': field('abstract'),
            'db'      : 'IEEE',
            'doc_type': doc_type,
        })
    return entries

ieee_records = []
for p in sorted(RAW.glob('mainsearch_ieee_part*.bib')):
    ieee_records.extend(parse_bibtex_all(p))

# ── 2. Parse ScienceDirect RIS ────────────────────────────────────────────────
def parse_ris(path):
    text = Path(path).read_text(encoding='utf-8', errors='replace')
    entries, cur = [], {}
    for line in text.splitlines():
        line = line.rstrip()
        if line.startswith('TY  -'):
            cur = {'doc_type': 'JOUR', 'db': 'ScienceDirect'}
        elif line.startswith('ER  -'):
            if cur.get('title'):
                entries.append(cur)
            cur = {}
        elif '  - ' in line:
            tag, _, val = line.partition('  - ')
            tag, val = tag.strip(), val.strip()
            if tag in ('TI', 'T1'):
                cur['title'] = val
            elif tag == 'AU':
                cur['authors'] = cur.get('authors','') + ('; ' if 'authors' in cur else '') + val
            elif tag == 'PY':
                cur['year'] = val[:4]
            elif tag in ('JO', 'J2'):
                cur.setdefault('source', val)
            elif tag == 'T2':
                cur.setdefault('source', val)
            elif tag == 'DO':
                # strip https://doi.org/ prefix
                doi = re.sub(r'^https?://doi\.org/', '', val).lower().strip()
                cur['doi'] = doi
            elif tag == 'AB':
                cur['abstract'] = cur.get('abstract','') + ' ' + val
            elif tag == 'TY':
                cur['doc_type'] = val
    for e in entries:
        for f in ('doi','abstract','source','authors','year'):
            e.setdefault(f, '')
    return entries

sd_records = parse_ris(RAW / 'mainsearch_sciencedirect.ris')

all_new = ieee_records + sd_records
print(f"IEEE records parsed     : {len(ieee_records)}")
print(f"ScienceDirect parsed    : {len(sd_records)}")
print(f"Total before dedup      : {len(all_new)}")

# ── 3. Dedup against existing corpus ─────────────────────────────────────────
existing = pd.read_excel(XLSX, sheet_name='Eligibility')

def normalise(s):
    return re.sub(r'[^a-z0-9]', '', str(s).lower())

exist_dois   = {
    re.sub(r'^https?://doi\.org/', '', str(d).lower().strip())
    for d in existing['doi'].dropna()
    if str(d).strip()
}
exist_titles = {normalise(t) for t in existing['title'].dropna()}

def is_dup(rec):
    doi = rec.get('doi','').strip()
    if doi and doi in exist_dois:
        return True
    return normalise(rec.get('title','')) in exist_titles

new_only = [r for r in all_new if not is_dup(r)]

# dedup within the new batch
seen, deduped = set(), []
for r in new_only:
    key = normalise(r.get('title',''))
    if key and key not in seen:
        seen.add(key)
        deduped.append(r)

print(f"After dedup vs corpus   : {len(deduped)}")

# ── 4. Eligibility assessment ─────────────────────────────────────────────────
RESIST_SIG  = ['resistance','non-adoption','reluctance','rejection',
               'inhibitor','hesitation','discontinuan','inertia','unwilling','avoidance']
BARRIER_SIG = ['barrier','obstacle','challenge','constraint',
               'hindrance','impediment','difficulty','difficulties']
PAYMENT_SIG = ['digital payment','mobile payment','e-payment','electronic payment',
               'mobile wallet','cashless','contactless payment','nfc payment',
               'qr payment','upi','mobile money','fintech payment','digital wallet']
TECH_SIG    = ['encryption','cryptograph','protocol design','algorithm','intrusion detection',
               'authentication scheme','hardware','circuit','neural network architecture',
               'convolutional','deep learning model','iot sensor','signcryption',
               'relay attack','emv protocol','distance bounding','tokenization']
SUPPLY_SIG  = ['supply chain','fintech startup','business model','revenue generation',
               'firm performance','gdp','trade volume','financial inclusion polic',
               'regulatory framework','merchant adoption','bank strategy']
DOMAIN_SIG  = ['health worker','tuberculosis','hiv','carbon emission','food waste',
               'waste sorting','vault security','agricultural business','livestock',
               'electric vehicle','ev charging','water','crop','egovernment',
               'health insurance','epidemiolog','clinical']

CONSUMER_CUE = ['consumer','customer','user','individual','elderly','senior','rural',
                'gender','generation','perceived','non-user','intention to use',
                'intention to adopt','bottom of the pyramid','bop']

def assess(rec):
    doc_type = rec.get('doc_type','').upper()
    # Conference proceedings → E6
    if doc_type == 'INPROCEEDINGS':
        # still capture content relevance in notes
        return 'no', 'E6'

    text = (rec.get('title','') + ' ' + rec.get('abstract','')).lower()

    if not any(s in text for s in PAYMENT_SIG):
        return 'no', 'E4'
    if any(s in text for s in TECH_SIG):
        return 'no', 'E2'
    if any(s in text for s in DOMAIN_SIG):
        return 'no', 'E4'
    if any(s in text for s in SUPPLY_SIG):
        return 'no', 'E3'

    if any(s in text for s in RESIST_SIG):
        return 'yes', ''
    if any(s in text for s in BARRIER_SIG):
        if any(c in text for c in CONSUMER_CUE):
            return 'yes', ''
        return 'no', 'E3'
    return 'no', 'E1'

for rec in deduped:
    rec['eligible'], rec['exclusion_reason'] = assess(rec)

yes_new = [r for r in deduped if r['eligible'] == 'yes']
no_new  = [r for r in deduped if r['eligible'] == 'no']

# ── 5. Print results ──────────────────────────────────────────────────────────
print(f"\nNew eligible (YES)       : {len(yes_new)}")
print(f"New excluded (NO)        : {len(no_new)}")

if yes_new:
    print("\n=== NEW ELIGIBLE PAPERS ===")
    for r in yes_new:
        print(f"[{r['db']}] {r['year']} | {r['title'][:90]}")
        print(f"  {r['abstract'][:160].strip()}")
        print()

print("=== NEW EXCLUDED PAPERS ===")
excl_groups = {}
for r in no_new:
    excl_groups.setdefault(r['exclusion_reason'],[]).append(r)
for code in sorted(excl_groups):
    print(f"\n  [{code}] — {len(excl_groups[code])} paper(s)")
    for r in excl_groups[code]:
        print(f"    [{r['db']}] {r['year']} | {r['title'][:75]}")

# ── 6. Show IEEE conference papers that WOULD be eligible if journals ─────────
ieee_conf_relevant = []
for r in deduped:
    if r.get('doc_type') == 'INPROCEEDINGS':
        text = (r.get('title','') + ' ' + r.get('abstract','')).lower()
        if any(s in text for s in RESIST_SIG) or (
            any(s in text for s in BARRIER_SIG) and
            any(c in text for c in CONSUMER_CUE)
        ):
            if any(s in text for s in PAYMENT_SIG):
                if not any(s in text for s in TECH_SIG):
                    ieee_conf_relevant.append(r)

if ieee_conf_relevant:
    print(f"\n=== IEEE CONFERENCE PAPERS — content-relevant but excluded as E6 ===")
    print("(Include only if you decide to extend scope to conference proceedings)")
    for r in ieee_conf_relevant:
        print(f"  {r['year']} | {r['title'][:85]}")

# ── 7. Append to xlsx ─────────────────────────────────────────────────────────
wb = load_workbook(XLSX)
ws = wb['Eligibility']
headers = {cell.value: cell.column for cell in ws[1]}

col = {k: headers.get(k) for k in
       ('title','authors','year','source','doi','abstract',
        'eligible','exclusion_reason','notes')}

next_row = ws.max_row + 1
# First remove any previously appended new-source rows (marked [NEW —])
rows_to_keep = []
for row in ws.iter_rows(min_row=2):
    note_cell = row[col['notes']-1] if col.get('notes') else None
    note_val = str(note_cell.value) if note_cell and note_cell.value else ''
    if '[NEW —' in note_val:
        for cell in row:
            cell.value = None
    else:
        rows_to_keep.append(row)

# Rebuild from row 2 (skip header)
for i, row in enumerate(rows_to_keep, start=2):
    for cell in row:
        ws.cell(row=i, column=cell.column).value = cell.value

next_row = len(rows_to_keep) + 2

appended = 0
for r in deduped:
    for field, c in col.items():
        if c:
            ws.cell(row=next_row, column=c).value = r.get(field, '')
    if col.get('notes'):
        note = f"[NEW — {r['db']}]"
        if r.get('doc_type') == 'INPROCEEDINGS':
            note += ' [conference paper]'
        ws.cell(row=next_row, column=col['notes']).value = note
    next_row += 1
    appended += 1

wb.save(XLSX)

# ── 8. Summary ────────────────────────────────────────────────────────────────
all_df = pd.read_excel(XLSX, sheet_name='Eligibility')
total_yes = (all_df['eligible'].astype(str).str.lower() == 'yes').sum()
total_no  = (all_df['eligible'].astype(str).str.lower() == 'no').sum()

print(f"\n=== UPDATED TOTALS ===")
print(f"Total rows in xlsx      : {len(all_df)}")
print(f"Total YES               : {total_yes}")
print(f"Total NO                : {total_no}")
print(f"Rows appended           : {appended}")
