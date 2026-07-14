"""
Second patch — fills remaining [CHECK] fields using values extracted from PDFs.
"""
from openpyxl import load_workbook
from pathlib import Path

XLSX = Path(r"D:\Research & Publications\review_DigPay-techResistance\corpus\eligibility_review.xlsx")
wb   = load_workbook(XLSX)
ws   = wb['Data Extraction']

headers   = {cell.value: cell.column for cell in ws[1]}
ID_COL    = headers['ID']
THEORY    = headers['Theory Framework']
COUNTRY   = headers['Country Context']
METHOD    = headers['Method']
N_COL     = headers['Sample Size']
RTYPE     = headers['Resistance Type']
DRIV      = headers['Resistance Drivers']
FIND      = headers['Key Finding']
NOTE      = headers['Manual Check Notes']

# ── Corrections from PDF reading ──────────────────────────────────────────────
CORRECTIONS = {
    # P06: lead author at Woxsen Univ Hyderabad + IIM Rohtak → India
    # hospitality MPS survey, n=308 already filled; only country was [CHECK]
    'P06': {
        'Country Context': 'India',
    },
    # P18: abstract confirmed n=484, Vietnam rural
    'P18': {
        'Sample Size': 484,
    },
    # P22: abstract confirmed Australia, n=851; country was wrong "Multi-country"
    'P22': {
        'Country Context': 'Australia',
        'Sample Size': 851,
        # Correct theory: not just "Trust model (TAM-based)" — IS Success + TCE + Valence
        'Theory Framework': 'Initial Trust Theory (IS Success Model + TCE + Valence Framework)',
        # Replace generic finding with real results
        'Key Finding': (
            'Perceived information quality, system quality, and service quality positively predict '
            'initial trust; perceived uncertainty negatively affects trust formation; initial trust '
            'drives perceived benefit and convenience, jointly predicting m-payment usage intention '
            '(n=851, Australia; PLS-SEM).'
        ),
    },
    # P23: UCSI Univ KL + CB-SEM; developing countries like Malaysia; n=402 tourists
    'P23': {
        'Country Context': 'Malaysia',
        'Method': 'Survey/SEM',       # was "MCDM/Modelling" — abstract says CB-SEM via AMOS
        'Sample Size': 402,
        'Key Finding': (
            'IRT relationships all supported: usage, value, and risk barriers hinder MPS adoption '
            'intention among tourists (n=402, Malaysia); coping theory results were counterintuitive; '
            'intentions are a valid predictor of actual booking behaviour (longitudinal design).'
        ),
    },
    # P25: Dimitrova 2024 Sweden — AR group n=388; AA group not extracted (similar design to P44)
    'P25': {
        'Sample Size': '388+ (AR group 388/1600 response rate; AA group N not stated in paper)',
    },
    # P37: abstract confirmed n=463 (Lang Son + Cao Bang provinces, Vietnam)
    'P37': {
        'Sample Size': 463,
    },
    # P41: PDF confirmed n=400 elderly consumers (60+), Malaysia
    'P41': {
        'Sample Size': 400,
        # Detailed drivers from full abstract findings — expand what was already corrected
        'Resistance Drivers': (
            'Perceived complexity (usage barrier); Perceived incompatibility; Cost barrier; '
            'Trust/distrust; Inertia/switching cost; Technology anxiety; Privacy concern; '
            'Security concern; Financial risk; Operational risk; Tradition/cash habit (moderator)'
        ),
        'Key Finding': (
            'Functional (complexity, incompatibility, cost), psychological (lack of trust, inertia, '
            'technology anxiety) and risk (privacy, security, financial, operational) barriers all '
            'significantly drive elderly resistance to mobile payment; resistance influences attitude '
            'and non-adoption intention; stickiness to cash moderates resistance → non-adoption '
            '(n=400, Malaysia, 60+ years).'
        ),
    },
    # P42: PDF confirmed n=454 textile weavers from top-10 Indian states
    'P42': {
        'Sample Size': 454,
    },
    # P44: Dimitrova et al. — two groups: 105 adopters-accepters + 388 adopters-resisters
    'P44': {
        'Sample Size': '493 (105 adopters-accepters + 388 adopters-resisters)',
    },
    # P45: PDF confirmed n=419 valid responses; WeChat users 50+, Suzhou China
    'P45': {
        'Sample Size': 419,
        'Country Context': 'China',   # was already China — confirm; N was missing
        'Key Finding': (
            'Perceived gamification effectiveness (driven by perceived enjoyment) contributes to '
            'attitude development, indirectly and directly influencing mobile payment adoption; '
            'perceived risk moderates attitude → intention, weakening it among the silver generation '
            '(n=419, WeChat users 50+, Suzhou, China).'
        ),
    },
}

COL_MAP = {
    'Theory Framework':  THEORY,
    'Country Context':   COUNTRY,
    'Method':            METHOD,
    'Sample Size':       N_COL,
    'Resistance Type':   RTYPE,
    'Resistance Drivers': DRIV,
    'Key Finding':       FIND,
    'Manual Check Notes': NOTE,
}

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
        changes.append((pid, field, str(old_val)[:55], str(new_val)[:55]))

wb.save(XLSX)
print(f"Saved. {len(changes)} cells updated.\n")
for pid, field, old, new in changes:
    print(f"{pid:<5} {field:<25} {old:<57} -> {new[:55]}")
