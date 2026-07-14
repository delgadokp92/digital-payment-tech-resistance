"""
Verified corrections to Data Extraction sheet.
Based on re-reading abstracts + literature knowledge.

Changes:
- Wrong findings (copyright notices, gap statements) → real findings
- Country errors → corrected from abstracts
- Sample sizes filled from abstract text
- Method errors fixed (P07 MCDM→Conceptual, P17 MCDM→SEM, P39 Conceptual→Survey)
- Resistance Type [CHECK] filled
- Incomplete driver lists expanded per abstract finding sentences
"""
import pandas as pd
from openpyxl import load_workbook
from pathlib import Path

XLSX = Path(r"D:\Research & Publications\review_DigPay-techResistance\corpus\eligibility_review.xlsx")
wb   = load_workbook(XLSX)
ws   = wb['Data Extraction']

# ── Build column index ────────────────────────────────────────────────────────
headers = {cell.value: cell.column for cell in ws[1]}
ID_COL      = headers['ID']
THEORY_COL  = headers['Theory Framework']
COUNTRY_COL = headers['Country Context']
METHOD_COL  = headers['Method']
N_COL       = headers['Sample Size']
PAY_COL     = headers['Payment Type']
RTYPE_COL   = headers['Resistance Type']
DRIV_COL    = headers['Resistance Drivers']
FIND_COL    = headers['Key Finding']
NOTE_COL    = headers['Manual Check Notes']

# ── Corrections dict ─────────────────────────────────────────────────────────
# Each entry: PID → {column_name: new_value}
# Only non-None values are written; None means "leave as-is"
CORRECTIONS = {
    'P02': {
        # Abstract says "Usage, risk, value and tradition barriers" — original had only tradition+infrastructure+age
        'Resistance Drivers': 'Usage barrier/complexity; Perceived risk; Value barrier; Tradition/cash habit; Age/generational barrier',
    },
    'P05': {
        # "China; China & Italy; Italy" is redundant
        'Country Context': 'China; Italy',
    },
    'P07': {
        # This is an Idea Corner / research agenda paper — NOT MCDM
        'Method': 'Conceptual/Review',
        # Finding was a copyright notice — replace with real content
        'Key Finding': (
            'DPS 2.0 (cashless, virtual, automated, flexible, faster, interoperable payments) '
            'promises to accelerate demonetisation but faces opportunism, security, and fraud concerns; '
            'five-area research agenda proposed covering digital wallets, cryptocurrency, virtual '
            'currency, facial recognition payment, and mobile payments.'
        ),
    },
    'P08': {
        # Abstract: "Data collected from 437 participants in Turkey"
        'Country Context': 'Turkey',
        # Barrier study = non-adoption resistance
        'Resistance Type': 'Non-adoption / pre-adoption resistance',
    },
    'P09': {
        # Finding says "usage, risk, and value barriers" — image+age already there but usage+risk missing
        'Resistance Drivers': 'Usage barrier/complexity; Perceived risk; Value barrier; Image barrier; Tradition/cash habit; Age/generational barrier',
    },
    'P10': {
        # Abstract: "341 users of mobile payments in the State of Kuwait"
        'Country Context': 'Kuwait',
        'Sample Size': 341,
        'Key Finding': (
            'Usage, value, risk, and tradition barriers significantly impede mobile payment adoption '
            'intention in Kuwait; image barrier is non-significant; perceived behavioural control '
            'and attitudes motivate adoption, while subjective norm is non-significant (IRT + TPB).'
        ),
    },
    'P13': {
        # IRT barriers study — resistance to usage/intention = non-adoption resistance
        'Resistance Type': 'Non-adoption / pre-adoption resistance',
    },
    'P14': {
        # Abstract: "A total of 348 valid samples were collected"
        'Sample Size': 348,
        # "Licensee MDPI, Basel, Switzerland" is publisher credit, not finding
        'Key Finding': (
            'Self-determination (antecedent of IRT) significantly reduces innovation resistance to '
            'mobile payment; resistance decreases when consumers\' psychological needs are fulfilled; '
            'PLS-SEM on 348 Taiwanese consumers confirms self-determination → resistance → intention path.'
        ),
    },
    'P16': {
        # Abstract: Karachi, Pakistan — not multi-country
        'Country Context': 'Pakistan',
        # "no studies were found" is a gap statement, not a finding
        'Key Finding': (
            'Combining TAM, UTAUT, and barrier constructs, intention to adopt m-payment significantly '
            'predicts usage behaviour in Pakistan; study fills gap by jointly testing barriers, drivers, '
            'and facilitators on 408 Karachi participants.'
        ),
    },
    'P17': {
        # Abstract: "data collected from 378 travelers"; uses SPSS and AMOS (SEM only — not MCDM)
        'Sample Size': 378,
        'Method': 'Survey/SEM',
        'Key Finding': (
            'All direct coping theory hypotheses accepted except mediating role of satisfaction; '
            'UTAUT2 and IRT factors produced counterintuitive findings on m-payment barriers in '
            'travel; social support and technology self-efficacy emerged as key enablers.'
        ),
    },
    'P19': {
        # Abstract: Tanzania study — UK was incorrectly included
        'Country Context': 'Tanzania',
        'Sample Size': 261,
    },
    'P20': {
        # Abstract: "questionnaire survey on 123 Chinese users"; "All rights reserved" is not a finding
        'Sample Size': 123,
        'Key Finding': (
            'Attitudes toward existing products, motivation, self-efficacy, innovativeness, and '
            'perceived risk as customer characteristics significantly affect innovation resistance '
            'to face recognition payment; resistance inversely predicts intention to use (China, n=123).'
        ),
    },
    'P21': {
        # NFC mobile payment barriers = non-adoption resistance
        'Resistance Type': 'Non-adoption / pre-adoption resistance',
    },
    'P24': {
        # 8 SSA countries (Uganda, Kenya, Nigeria, Ghana, Senegal, Ivory Coast, Cameroon, DRC) — UK is wrong
        'Country Context': 'Sub-Saharan Africa (multi-country)',
    },
    'P26': {
        # Abstract: "Survey data collected from 254 current users in the UK"
        'Sample Size': 254,
        # Abstract: inhibitors = "poor quality of system, information, and service" — add service quality
        'Resistance Drivers': 'Service/system quality failure; Age/generational barrier',
    },
    'P27': {
        # Abstract: "416 valid answers were submitted by banking customers"
        'Sample Size': 416,
        # Current finding was generic — replace with results
        'Key Finding': (
            'Value, risk, and image barriers significantly hinder cashless payment adoption in Thailand; '
            'only tradition/conventional barrier showed a negative direction; men experience '
            'greater adoption challenges than women; image barrier ranked as most influential.'
        ),
    },
    'P29': {
        # Abstract: explicitly "Central and Eastern European (CEE) countries"
        'Country Context': 'Central and Eastern Europe (CEE, multi-country)',
    },
    'P34': {
        # Abstract: "conducted in Saudi Arabia ... sample size of 297"
        'Country Context': 'Saudi Arabia',
        'Sample Size': 297,
        # Current finding was about generalizability limitation — replace with actual results
        'Key Finding': (
            'Personalization and privacy invasion significantly impact perceived value of information '
            'disclosure; privacy invasion driven by perceived severity, structural assurance, and '
            'response cost; both PVD and privacy invasion significantly predict continued contactless '
            'payment intention (personalization–privacy paradox mechanism, Saudi Arabia, n=297).'
        ),
    },
    'P35': {
        # Abstract: "Data collected from 386 Taiwanese middle-aged and older adults"
        'Country Context': 'Taiwan',
        'Sample Size': 386,
    },
    'P38': {
        # Finding was cut off mid-sentence — complete from abstract
        'Key Finding': (
            'MURA model (monologue, uncertainty, restriction, ambiguity) derived from DART model '
            'mediates the access barrier and resistance to full DPM adoption; Swedish and German '
            'bank customers experienced all four value co-destruction attributes, indicating '
            'temporary vulnerability during service failure.'
        ),
    },
    'P39': {
        # Abstract describes empirical survey of senior citizens — not purely conceptual
        'Method': 'Survey/SEM',
        # Generic suggestion → real finding
        'Key Finding': (
            'Technology anxiety significantly moderates the trust–satisfaction–intention relationship '
            'for facial recognition payment among senior citizens in Tangshan, China; higher anxiety '
            'suppresses adoption despite positive trust/satisfaction; digital literacy training proposed.'
        ),
    },
    'P40': {
        # Abstract: "collected data from 392 FRP users from China"; generic SEM comment → real finding
        'Sample Size': 392,
        'Key Finding': (
            'Relative advantage and privacy risk are the two most influential predictors of facial '
            'recognition payment use (China, n=392); personal innovativeness moderates the effect '
            'of negative valence (risk, technophobia, complexity) on behavioural intention.'
        ),
    },
    'P41': {
        # Abstract mentions "functional, psychological and risk barriers" — current has only 2 drivers
        'Resistance Drivers': 'Perceived risk; Tradition/cash habit; Usage barrier/complexity; Value barrier; Image barrier; Self-efficacy/digital literacy',
    },
    'P44': {
        # Abstract: five barriers studied — current only has "Impersonalization"
        'Resistance Drivers': 'Impersonalization; Privacy concern; Access barrier; Usage barrier/complexity; Value barrier; Trust/distrust',
        'Key Finding': (
            'Privacy and access barriers impede full DPM adoption among adopters-accepters (young '
            'Swedish bank customers); adopters-resisters perceive all five barriers as significant, '
            'with impersonalisation as the key determinant of resistance; barriers exert stronger '
            'negative effects among customers with extensive DPM experience.'
        ),
    },
}

# ── Column name → column index map for writing ───────────────────────────────
COL_MAP = {
    'Theory Framework':  THEORY_COL,
    'Country Context':   COUNTRY_COL,
    'Method':            METHOD_COL,
    'Sample Size':       N_COL,
    'Payment Type':      PAY_COL,
    'Resistance Type':   RTYPE_COL,
    'Resistance Drivers': DRIV_COL,
    'Key Finding':       FIND_COL,
    'Manual Check Notes': NOTE_COL,
}

# ── Apply corrections ─────────────────────────────────────────────────────────
changes = []
for row_idx in range(2, ws.max_row + 1):
    pid = str(ws.cell(row=row_idx, column=ID_COL).value or '').strip()
    if pid not in CORRECTIONS:
        continue
    for field, new_val in CORRECTIONS[pid].items():
        col = COL_MAP.get(field)
        if col is None:
            continue
        old_val = ws.cell(row=row_idx, column=col).value
        ws.cell(row=row_idx, column=col).value = new_val
        changes.append((pid, field, str(old_val)[:60], str(new_val)[:60]))

wb.save(XLSX)

print(f"Saved. {len(changes)} cells updated.\n")
print(f"{'PID':<5} {'Field':<25} {'Old':<62} {'New'}")
print('-'*160)
for pid, field, old, new in changes:
    print(f"{pid:<5} {field:<25} {old:<62} {new}")
