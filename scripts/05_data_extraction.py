"""
Stage 1: Data extraction for all 49 eligible papers.
Creates a 'Data Extraction' sheet in eligibility_review.xlsx.
Fields pre-filled from title+abstract; uncertain fields marked [CHECK].
"""
import re, sys
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from pathlib import Path

sys.stdout.reconfigure(encoding='utf-8')

XLSX = Path(r"D:\Research & Publications\review_DigPay-techResistance\corpus\eligibility_review.xlsx")

df = pd.read_excel(XLSX, sheet_name='Eligibility')
yes = df[df['eligible'].astype(str).str.lower() == 'yes'].reset_index(drop=True)
print(f"Extracting from {len(yes)} eligible papers...")

# ── Helper ────────────────────────────────────────────────────────────────────
def txt(row):
    return (str(row.get('title','')) + ' ' + str(row.get('abstract',''))).lower()

def first_match(text, patterns):
    for pat, label in patterns:
        if re.search(pat, text, re.IGNORECASE):
            return label
    return '[CHECK]'

def multi_match(text, patterns):
    found = []
    for pat, label in patterns:
        if re.search(pat, text, re.IGNORECASE) and label not in found:
            found.append(label)
    return '; '.join(found) if found else '[CHECK]'

# ── 1. Theory / Framework ─────────────────────────────────────────────────────
THEORY_PATS = [
    (r'innovation resistance theory|(?<!\w)irt(?!\w)', 'IRT'),
    (r'push.pull.mooring|(?<!\w)ppm(?!\w)', 'PPM'),
    (r'coping theory', 'Coping Theory'),
    (r'dart model|dialogue.*access.*risk.*transparency', 'DART'),
    (r'status quo bias', 'Status Quo Bias'),
    (r'privacy calculus', 'Privacy Calculus'),
    (r'dual factor', 'Dual Factor Theory'),
    (r'valence theory|positive and negative valence', 'Valence Theory'),
    (r'protection motivation', 'PMT'),
    (r'unified theory.*acceptance|utaut', 'UTAUT/UTAUT2'),
    (r'technology acceptance model|(?<!\w)tam(?!\w)', 'TAM'),
    (r'theory of planned behaviour|(?<!\w)tpb(?!\w)', 'TPB'),
    (r'diffusion of innovation|(?<!\w)doi(?!\w)', 'DOI'),
    (r'interpretive structural model|(?<!\w)ism(?!\w)', 'ISM'),
    (r'fuzzy.*promethee|promethee', 'Fuzzy PROMETHEE'),
    (r'sentiment analysis|bert|indobert', 'NLP/Sentiment Analysis'),
    (r'cluster analysis', 'Cluster Analysis'),
    (r'value.based adoption|(?<!\w)vam(?!\w)', 'VAM'),
]

def get_theory(row):
    t = txt(row)
    found = []
    for pat, label in THEORY_PATS:
        if re.search(pat, t, re.IGNORECASE) and label not in found:
            found.append(label)
    return '; '.join(found) if found else '[CHECK]'

# ── 2. Country / Context ──────────────────────────────────────────────────────
COUNTRY_PATS = [
    (r'\bindia\b|\bindian\b', 'India'),
    (r'\bchina\b|\bchinese\b', 'China'),
    (r'\bindonesia\b|\bindonesian\b', 'Indonesia'),
    (r'\bmalaysia\b|\bmalaysian\b', 'Malaysia'),
    (r'\bpakistan\b|\bpakistani\b', 'Pakistan'),
    (r'\bvietnam\b|\bvietnamese\b', 'Vietnam'),
    (r'\btaiwan\b', 'Taiwan'),
    (r'\bthailand\b|\bthai\b', 'Thailand'),
    (r'\boman\b', 'Oman'),
    (r'\bnigeria\b|\bnigerian\b', 'Nigeria'),
    (r'\btanzania\b', 'Tanzania'),
    (r'\bsweden\b|\bswedish\b', 'Sweden'),
    (r'\bchina\b.*\bitaly\b|\bitaly\b.*\bchina\b', 'China & Italy'),
    (r'\bitaly\b|\bitalian\b', 'Italy'),
    (r'\bu\.s\b|\bunited states\b|\bamerican\b', 'USA'),
    (r'\buk\b|\bunited kingdom\b|\bbritish\b', 'UK'),
    (r'\bkenya\b', 'Kenya'),
    (r'\bafrica\b|\bsub.saharan\b', 'Sub-Saharan Africa'),
    (r'\bemerging econom|\bdeveloping countr|\bdeveloping nation', 'Developing economy (unspecified)'),
    (r'\bmulti.countr|\bcross.countr|\binternational', 'Multi-country'),
]

def get_country(row):
    t = txt(row)
    found = []
    for pat, label in COUNTRY_PATS:
        if re.search(pat, t, re.IGNORECASE) and label not in found:
            found.append(label)
    return '; '.join(found) if found else '[CHECK]'

# ── 3. Method ─────────────────────────────────────────────────────────────────
METHOD_PATS = [
    (r'sentiment analysis|bert|machine learning.*comment|nlp', 'Computational/NLP'),
    (r'qualitative|interview|focus group|thematic analysis', 'Qualitative'),
    (r'mixed method|mixed research|two.stage|sem.ann|hybrid sem', 'Mixed methods'),
    (r'systematic review|meta.analysis|bibliometric', 'Review/Bibliometric'),
    (r'conceptual|framework.*propose|propose.*framework', 'Conceptual'),
    (r'experiment|randomized|rct', 'Experiment'),
    (r'survey|questionnaire|pls.sem|pls–sem|structural equation|sem\b', 'Survey/SEM'),
    (r'fuzzy|mcdm|promethee|ism\b|interpretive structural', 'MCDM/Modelling'),
    (r'regression', 'Regression'),
    (r'anova|analysis of variance', 'ANOVA'),
]

def get_method(row):
    t = txt(row)
    found = []
    for pat, label in METHOD_PATS:
        if re.search(pat, t, re.IGNORECASE) and label not in found:
            found.append(label)
    return '; '.join(found) if found else '[CHECK]'

# ── 4. Sample size ────────────────────────────────────────────────────────────
SAMPLE_RE = re.compile(
    r'(?:n\s*=\s*|sample\s+(?:of\s+)?|collected\s+(?:from\s+)?|'
    r'(?:survey|questionnaire)(?:\s+\w+){0,3}\s+)'
    r'(\d[\d,]+)\s*(?:respondents?|participants?|responses?|users?|consumers?|samples?)',
    re.IGNORECASE)

def get_sample(row):
    ab = str(row.get('abstract', ''))
    m = SAMPLE_RE.search(ab)
    if m:
        return m.group(1).replace(',', '')
    # try simpler: any number followed by respondents/participants
    m2 = re.search(r'(\d[\d,]+)\s*(?:respondents?|participants?|responses?)', ab, re.IGNORECASE)
    if m2:
        return m2.group(1).replace(',', '')
    method = get_method(row)
    if 'Qualitative' in method or 'Conceptual' in method or 'Review' in method:
        return 'N/A'
    return '[CHECK]'

# ── 5. Payment type ───────────────────────────────────────────────────────────
PAYMENT_PATS = [
    (r'facial recognition payment|(?<!\w)frp(?!\w)', 'Facial Recognition Payment'),
    (r'\bqris\b|quick response code indonesian standard', 'QRIS (QR payment)'),
    (r'\bnfc\b|near.field communication.*payment', 'NFC payment'),
    (r'\bupi\b|unified payment interface', 'UPI'),
    (r'mobile wallet|m.wallet|digital wallet|e.wallet', 'Mobile wallet'),
    (r'cashless.*fare|transit.*payment|transport.*payment|fare.*payment', 'Cashless transit payment'),
    (r'mobile payment|m.payment|mobile money', 'Mobile payment'),
    (r'digital payment', 'Digital payment (general)'),
    (r'contactless payment', 'Contactless payment'),
    (r'e.payment|electronic payment', 'E-payment'),
    (r'fintech.*payment|payment.*fintech', 'Fintech payment'),
    (r'cashless', 'Cashless payment'),
]

def get_payment(row):
    t = txt(row)
    found = []
    for pat, label in PAYMENT_PATS:
        if re.search(pat, t, re.IGNORECASE) and label not in found:
            found.append(label)
    return '; '.join(found) if found else '[CHECK]'

# ── 6. Resistance type ────────────────────────────────────────────────────────
def get_resistance_type(row):
    t = txt(row)
    types = []
    if re.search(r'non.adopt|reluctan|hesitat|rejection|refus|unwilling|oppose', t, re.IGNORECASE):
        types.append('Non-adoption / pre-adoption resistance')
    if re.search(r'discontinu|abandon|switch.*away|reversion|post.adopt', t, re.IGNORECASE):
        types.append('Discontinuance / post-adoption resistance')
    if re.search(r'postpone|delay|wait', t, re.IGNORECASE):
        types.append('Postponement')
    if re.search(r'inertia|status quo|stick.*cash', t, re.IGNORECASE):
        types.append('Inertia / status quo')
    if re.search(r'full.adopt.*resist|resist.*full.adopt|adopter.resister', t, re.IGNORECASE):
        types.append('Resistance to full adoption')
    if re.search(r'\bbarrier\b', t, re.IGNORECASE) and not types:
        types.append('Barrier-based (type unspecified)')
    return '; '.join(types) if types else '[CHECK]'

# ── 7. Resistance drivers ─────────────────────────────────────────────────────
DRIVER_PATS = [
    (r'privacy concern|privacy risk|invasion of privacy', 'Privacy concern'),
    (r'security concern|perceived security|security risk', 'Security concern'),
    (r'perceived risk|risk barrier|financial risk|performance risk', 'Perceived risk'),
    (r'trust|distrust|lack of trust|initial trust', 'Trust/distrust'),
    (r'tradition barrier|traditional payment|cash preference|stickiness to cash|attachment to cash', 'Tradition/cash habit'),
    (r'usage barrier|ease of use|complexity|difficult to use|usability', 'Usage barrier/complexity'),
    (r'value barrier|perceived value|relative advantage', 'Value barrier'),
    (r'image barrier|social image|status', 'Image barrier'),
    (r'technology anxiety|techno.anxiety|technophobia|computer anxiety', 'Technology anxiety'),
    (r'social influence|social norm|subjective norm|peer pressure', 'Social influence'),
    (r'self.efficacy|digital literacy|lack of knowledge|awareness', 'Self-efficacy/digital literacy'),
    (r'infrastructure|connectivity|network|internet access', 'Infrastructure barrier'),
    (r'cost|fee|transaction cost|financial cost', 'Cost barrier'),
    (r'age|elderly|older adult|senior|generational', 'Age/generational barrier'),
    (r'gender|women|female', 'Gender barrier'),
    (r'inertia|habit|switching cost|lock.in', 'Inertia/switching cost'),
    (r'impersonali[sz]|human touch|lack of human', 'Impersonalization'),
]

def get_drivers(row):
    t = txt(row)
    found = []
    for pat, label in DRIVER_PATS:
        if re.search(pat, t, re.IGNORECASE) and label not in found:
            found.append(label)
    return '; '.join(found) if found else '[CHECK]'

# ── 8. Key finding (heuristic: last 2 sentences of abstract) ─────────────────
def get_finding(row):
    ab = str(row.get('abstract', '')).strip()
    # split on sentence boundaries
    sentences = re.split(r'(?<=[.!?])\s+', ab)
    # prefer sentences with finding keywords
    FIND_KW = ['find', 'found', 'result', 'reveal', 'suggest', 'conclude',
               'show', 'indicate', 'demonstrate', 'identify', 'significant']
    hits = [s for s in sentences if any(k in s.lower() for k in FIND_KW)]
    if hits:
        return hits[-1][:250]
    # fallback: last sentence
    return sentences[-1][:250] if sentences else '[CHECK]'

# ── Build extraction rows ─────────────────────────────────────────────────────
records = []
for _, row in yes.iterrows():
    records.append({
        'ID'                : f"P{_ + 1:02d}",
        'Title'             : str(row.get('title', '')),
        'Authors'           : str(row.get('authors', '')),
        'Year'              : str(row.get('year', '')),
        'Journal'           : str(row.get('source', '')),
        'DOI'               : str(row.get('doi', '')),
        'Theory_Framework'  : get_theory(row),
        'Country_Context'   : get_country(row),
        'Method'            : get_method(row),
        'Sample_Size'       : get_sample(row),
        'Payment_Type'      : get_payment(row),
        'Resistance_Type'   : get_resistance_type(row),
        'Resistance_Drivers': get_drivers(row),
        'Key_Finding'       : get_finding(row),
        'Manual_Check_Notes': str(row.get('notes', '')).replace('nan','').strip(),
    })

ext_df = pd.DataFrame(records)

# ── Write to new sheet ────────────────────────────────────────────────────────
wb = load_workbook(XLSX)

# Remove old extraction sheet if exists
if 'Data Extraction' in wb.sheetnames:
    del wb['Data Extraction']

ws = wb.create_sheet('Data Extraction')

# Header style
H_FILL  = PatternFill('solid', fgColor='1F3864')
H_FONT  = Font(bold=True, color='FFFFFF', size=10)
C_FILL  = PatternFill('solid', fgColor='D6E4F0')
CHK_FILL = PatternFill('solid', fgColor='FFF2CC')
THIN    = Side(style='thin', color='AAAAAA')
BORDER  = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

headers = list(ext_df.columns)
col_widths = {
    'ID': 6, 'Title': 45, 'Authors': 25, 'Year': 6, 'Journal': 25,
    'DOI': 20, 'Theory_Framework': 28, 'Country_Context': 22,
    'Method': 22, 'Sample_Size': 12, 'Payment_Type': 25,
    'Resistance_Type': 30, 'Resistance_Drivers': 40,
    'Key_Finding': 55, 'Manual_Check_Notes': 25,
}

# Write header row
for col_idx, h in enumerate(headers, 1):
    cell = ws.cell(row=1, column=col_idx, value=h.replace('_', ' '))
    cell.fill  = H_FILL
    cell.font  = H_FONT
    cell.border = BORDER
    cell.alignment = Alignment(wrap_text=True, vertical='center')
    ws.column_dimensions[get_column_letter(col_idx)].width = col_widths.get(h, 15)

ws.row_dimensions[1].height = 30

# Write data rows
for row_idx, rec in enumerate(records, 2):
    alt = (row_idx % 2 == 0)
    for col_idx, h in enumerate(headers, 1):
        val = rec[h]
        cell = ws.cell(row=row_idx, column=col_idx, value=val)
        cell.border = BORDER
        cell.alignment = Alignment(wrap_text=True, vertical='top')
        if '[CHECK]' in str(val):
            cell.fill = CHK_FILL
        elif alt:
            cell.fill = C_FILL

ws.freeze_panes = 'B2'
ws.auto_filter.ref = f'A1:{get_column_letter(len(headers))}1'

wb.save(XLSX)
print(f"Data Extraction sheet written — {len(records)} rows")

# ── Check completeness ────────────────────────────────────────────────────────
check_counts = {}
for rec in records:
    for k, v in rec.items():
        if '[CHECK]' in str(v):
            check_counts[k] = check_counts.get(k, 0) + 1

print("\nFields needing manual verification ([CHECK] count):")
for field, count in sorted(check_counts.items(), key=lambda x: -x[1]):
    print(f"  {field:<25} : {count} / {len(records)}")
