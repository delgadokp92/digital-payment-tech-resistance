"""
Add the 7 newly included papers (re-screened from E6) to the Data Extraction sheet.
Assigns IDs P50-P56. Auto-extracts fields from abstracts.
"""
import re, sys
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
from pathlib import Path

sys.stdout.reconfigure(encoding='utf-8')

XLSX = Path(r"D:\Research & Publications\review_DigPay-techResistance\corpus\eligibility_review.xlsx")
wb   = load_workbook(XLSX)
ws_e = wb['Eligibility']
ws_x = wb['Data Extraction']

# ── Get headers ───────────────────────────────────────────────────────────────
eh = {c.value: c.column for c in ws_e[1]}
E_TITLE  = eh['title']
E_AUTH   = eh.get('authors')
E_YEAR   = eh.get('year')
E_SRC    = eh.get('source')
E_DOI    = eh.get('doi')
E_ABS    = eh.get('abstract')
E_ELIG   = eh['eligible']
E_NOTES  = eh.get('notes')

xh = {c.value: c.column for c in ws_x[1]}
# Get column order from existing extraction sheet
X_COLS = [ws_x.cell(1, c).value for c in range(1, ws_x.max_column + 1)]

YELLOW = PatternFill(start_color='FFFF00', end_color='FFFF00', fill_type='solid')

# ── Extraction helpers (same as 05_data_extraction.py) ───────────────────────
THEORY_PATS = [
    (r'innovation resistance theory|(?<!\w)irt(?!\w)', 'IRT'),
    (r'push.pull.mooring|(?<!\w)ppm(?!\w)', 'PPM'),
    (r'unified theory.*acceptance|utaut', 'UTAUT/UTAUT2'),
    (r'technology acceptance model|(?<!\w)tam(?!\w)', 'TAM'),
    (r'protection motivation|(?<!\w)pmt(?!\w)', 'PMT'),
    (r'theory of planned behaviour|(?<!\w)tpb(?!\w)', 'TPB'),
    (r'status.quo bias', 'Status Quo Bias'),
    (r'diffusion of innovation|(?<!\w)doi(?!\w)', 'DOI'),
    (r'privacy calculus', 'Privacy Calculus'),
    (r'valence theory|valence framework', 'Valence Theory'),
    (r'coping theory', 'Coping Theory'),
    (r'dual factor|dual.factor', 'Dual Factor Theory'),
    (r'trust model|initial trust', 'Trust/Initial Trust Model'),
    (r'prospect theory', 'Prospect Theory'),
    (r'expectation.confirmation', 'ECM'),
]
METHOD_PATS = [
    (r'structural equation|(?<!\w)sem(?!\w)|pls.sem|cb.sem', 'Survey/SEM'),
    (r'qualitative|interview|focus group|thematic|grounded theory|netnograph', 'Qualitative'),
    (r'mcdm|best.worst|promethee|fuzzy|ahp|ism\b|interpretive structural', 'MCDM/Modelling'),
    (r'regression', 'Regression'),
    (r'factor analysis|efa\b|cfa\b', 'Survey/Factor Analysis'),
    (r'bertopic|sentiment analysis|nlp|text mining|machine learning', 'Computational/NLP'),
    (r'conceptual|literature review|framework\s+develop', 'Conceptual'),
    (r'mixed method', 'Mixed methods'),
]
SAMPLE_RE = re.compile(
    r'(\d[\d,]+)\s+(?:valid\s+)?(?:respondents?|participants?|responses?|users?|consumers?'
    r'|samples?|questionnaires?|tourists?|students?)',
    re.IGNORECASE
)
N2_RE = re.compile(r'n\s*=\s*(\d{2,4})', re.IGNORECASE)

PAYMENT_PATS = [
    (r'qris|qr.code.*payment|quick response.*standard', 'QRIS (QR payment)'),
    (r'facial recognition payment|face recognition payment|(?<!\w)frp(?!\w)', 'Facial Recognition Payment'),
    (r'mobile wallet|m.wallet|digital wallet|e.wallet|ewallet', 'Mobile wallet'),
    (r'contactless', 'Contactless payment'),
    (r'nfc.*payment|near.field', 'NFC payment'),
    (r'mobile payment|m.payment|mobile pay', 'Mobile payment'),
    (r'digital payment|e.payment|electronic payment', 'Digital payment (general)'),
    (r'cashless', 'Cashless payment'),
    (r'fintech.*payment|payment.*fintech', 'Fintech payment'),
]
RESIST_TYPE_PATS = [
    (r'discontinuanc|switch.*away|stop using|abandon', 'Discontinuance / post-adoption resistance'),
    (r'non.adopt|not adopt|refus.*adopt|resist.*adopt', 'Non-adoption / pre-adoption resistance'),
    (r'postpone|delay.*adopt|defer', 'Postponement'),
    (r'inertia|status.quo', 'Inertia / status quo'),
    (r'full.adopt|complete.*adopt|fully adopt', 'Resistance to full adoption'),
    (r'barrier|inhibit|obstacle|challenge|hinder', 'Barrier-based (type unspecified)'),
]
DRIVER_PATS = [
    (r'perceived risk|risk barrier|risk concern', 'Perceived risk'),
    (r'trust|distrust|lack.*trust', 'Trust/distrust'),
    (r'privacy|data concern', 'Privacy concern'),
    (r'security concern|security risk', 'Security concern'),
    (r'usage barrier|complex|difficult.*use|ease of use', 'Usage barrier/complexity'),
    (r'value barrier|perceived value|relative advantage', 'Value barrier'),
    (r'image barrier|social image|peer influence', 'Image barrier'),
    (r'tradition|cash habit|habit|inertia', 'Tradition/cash habit'),
    (r'cost barrier|fee|afford|expensive', 'Cost barrier'),
    (r'infrastructure|connectivity|network|internet access', 'Infrastructure barrier'),
    (r'self.efficacy|digital literacy|literacy|knowledge|awareness', 'Self-efficacy/digital literacy'),
    (r'age|elder|older|senior|generational', 'Age/generational barrier'),
    (r'gender|women|female', 'Gender barrier'),
    (r'social influence|peer|family|norm', 'Social influence'),
    (r'technology anxiety|technophobia|technophobia', 'Technology anxiety'),
    (r'impersonal|human touch', 'Impersonalization'),
    (r'switching cost|lock.in|inertia', 'Inertia/switching cost'),
    (r'financial inclusion|unbanked|exclusion', 'Financial exclusion/access barrier'),
]

def extract_theory(text):
    hits = []
    for pat, label in THEORY_PATS:
        if re.search(pat, text, re.IGNORECASE) and label not in hits:
            hits.append(label)
    return '; '.join(hits) if hits else '[CHECK]'

def extract_method(text):
    hits = []
    for pat, label in METHOD_PATS:
        if re.search(pat, text, re.IGNORECASE) and label not in hits:
            hits.append(label)
    return '; '.join(hits) if hits else '[CHECK]'

def extract_payment(text):
    hits = []
    for pat, label in PAYMENT_PATS:
        if re.search(pat, text, re.IGNORECASE) and label not in hits:
            hits.append(label)
    return '; '.join(hits) if hits else '[CHECK]'

def extract_rtype(text):
    for pat, label in RESIST_TYPE_PATS:
        if re.search(pat, text, re.IGNORECASE):
            return label
    return 'Barrier-based (type unspecified)'

def extract_drivers(text):
    hits = []
    for pat, label in DRIVER_PATS:
        if re.search(pat, text, re.IGNORECASE) and label not in hits:
            hits.append(label)
    return '; '.join(hits) if hits else '[CHECK]'

def extract_n(text):
    hits = SAMPLE_RE.findall(text) + N2_RE.findall(text)
    hits = [h.replace(',','') for h in hits if 20 <= int(h.replace(',','')) <= 9999]
    return hits[0] if hits else None

# ── Find the 7 new YES papers in Eligibility sheet ───────────────────────────
NEW_FRAGS = [
    'assessing inhibitors to digital payment adoption',
    'driving digital payment adoption: addressing key barriers for smes',
    'inhibitors and facilitators for mobile payment adoption in australia',
    'use of facial recognition for online business with the perspective',
    'exploring the adoption of mobile wallets among people in age group 40',
    'role of digital wallets in the financial inclusion of employed students',
    'exploring user sentiments and adoption barriers in e-wallet services',
]

new_papers = []
for row in range(2, ws_e.max_row + 1):
    notes = str(ws_e.cell(row=row, column=E_NOTES).value or '')
    if 'Re-screened E6 -> YES' not in notes:
        continue
    title = str(ws_e.cell(row=row, column=E_TITLE).value or '')
    nt = title.lower()
    if any(frag in nt for frag in NEW_FRAGS):
        new_papers.append({
            'title': title,
            'authors': str(ws_e.cell(row=row, column=E_AUTH).value or '') if E_AUTH else '',
            'year':    str(ws_e.cell(row=row, column=E_YEAR).value or '') if E_YEAR else '',
            'source':  str(ws_e.cell(row=row, column=E_SRC).value or '') if E_SRC else '',
            'doi':     str(ws_e.cell(row=row, column=E_DOI).value or '') if E_DOI else '',
            'abstract': str(ws_e.cell(row=row, column=E_ABS).value or '') if E_ABS else '',
        })

print(f"Found {len(new_papers)} new papers to add to Data Extraction.\n")

# ── Assign IDs (P50–P56) ─────────────────────────────────────────────────────
existing_ids = [str(ws_x.cell(r, xh['ID']).value or '') for r in range(2, ws_x.max_row + 1)]
next_num = max((int(re.sub(r'\D','',i)) for i in existing_ids if re.search(r'\d+',i)), default=49) + 1

new_rows = []
for i, p in enumerate(new_papers):
    pid = f'P{next_num + i:02d}'
    text = p['abstract']
    n = extract_n(text)
    row_data = {
        'ID':                pid,
        'Title':             p['title'],
        'Authors':           p['authors'],
        'Year':              p['year'],
        'Journal':           p['source'],
        'DOI':               p['doi'] if p['doi'] != 'nan' else None,
        'Theory Framework':  extract_theory(text),
        'Country Context':   '[CHECK]',
        'Method':            extract_method(text),
        'Sample Size':       int(n) if n else '[CHECK]',
        'Payment Type':      extract_payment(text),
        'Resistance Type':   extract_rtype(text),
        'Resistance Drivers': extract_drivers(text),
        'Key Finding':       (text[:300] + '...') if text else '[CHECK]',
        'Manual Check Notes': '[NEW — IEEE re-screened; verify all fields]',
    }
    new_rows.append(row_data)
    print(f"{pid}: {p['title'][:70]}")

# ── Append rows to Data Extraction sheet ─────────────────────────────────────
for row_data in new_rows:
    new_row_idx = ws_x.max_row + 1
    for col_name, val in row_data.items():
        if col_name in xh:
            ws_x.cell(row=new_row_idx, column=xh[col_name]).value = val
            if val == '[CHECK]':
                ws_x.cell(row=new_row_idx, column=xh[col_name]).fill = YELLOW

wb.save(XLSX)
print(f"\nAdded {len(new_rows)} rows to Data Extraction sheet.")

# ── Print exclusion summary from Eligibility sheet ────────────────────────────
df = pd.read_excel(XLSX, sheet_name='Eligibility')
yes = (df['eligible'].astype(str).str.lower() == 'yes').sum()
excl_counts = df[df['eligible'].astype(str).str.lower() != 'yes']['exclusion_reason'].value_counts()
print(f"\n=== FINAL CORPUS: {yes} papers ===")
print("\nExclusion breakdown:")
for code, cnt in excl_counts.sort_index().items():
    print(f"  {code}: {cnt}")
